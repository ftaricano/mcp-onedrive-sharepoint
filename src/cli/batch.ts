import { closeSync, constants as fsConstants, fstatSync, openSync, readSync } from "node:fs";
import { StringDecoder } from "node:string_decoder";
import { type ToolHandler, type ToolRegistry } from "../tools/registry.js";
import { resolveLocalPath } from "../utils/local-path.js";
import { redactDiagnostic, redactOutput } from "../utils/redaction.js";
import { extractText } from "./args.js";
import {
  CLI_EXIT_CODES, type ClassifiedCliError, type CliErrorEnvelope,
  classifyCliError, classifyToolErrorResult, createCliError,
} from "./errors.js";
import { validateToolArgs } from "./validate.js";

export const MAX_BATCH_ITEMS = 100;
export const MAX_BATCH_LINE_BYTES = 64 * 1024;
export const MAX_BATCH_BYTES = 1024 * 1024;
export const DEFAULT_BATCH_CONCURRENCY = 3;
export const MIN_BATCH_CONCURRENCY = 1;
export const MAX_BATCH_CONCURRENCY = 5;

const ALLOWED_ITEM_KEYS = new Set(["id", "tool", "args"]);

export interface BatchOptions {
  concurrency: number;
  failFast: boolean;
  filePath?: string;
}

export type BatchItemResult =
  | { index: number; id?: string; tool: string; ok: true; result: unknown }
  | { index: number; id?: string; tool: string; ok: false; error: CliErrorEnvelope["error"] };

export interface BatchRunDeps {
  registry: ToolRegistry;
  bootstrap: () => Promise<void>;
  stdin: AsyncIterable<string | Buffer | Uint8Array>;
  stdout: Pick<NodeJS.WriteStream, "write">;
  stderr: Pick<NodeJS.WriteStream, "write">;
  emitBatchError: (classified: ClassifiedCliError) => number;
}

type PreparedItem =
  | { index: number; id?: string; tool: string; valid: true; handler: ToolHandler; args: Record<string, unknown> }
  | { index: number; id?: string; tool: string; valid: false; classified: ClassifiedCliError };

type CompletedEntry = { line: BatchItemResult; exitCode: number; classified?: ClassifiedCliError };

class BatchInputError extends Error {}

const isPlainObject = (v: unknown): v is Record<string, unknown> =>
  typeof v === "object" && v !== null && !Array.isArray(v);

export function parseBatchOptions(argv: string[]): BatchOptions {
  let concurrency = DEFAULT_BATCH_CONCURRENCY;
  let failFast = false;
  let filePath: string | undefined;

  for (let i = 0; i < argv.length; i++) {
    const token = argv[i];
    if (!token.startsWith("--")) {
      throw new BatchInputError(`Unexpected positional argument "${redactDiagnostic(token)}" for "batch".`);
    }
    const eqIdx = token.indexOf("=");
    const key = eqIdx !== -1 ? token.slice(2, eqIdx) : token.slice(2);
    const rawValue = eqIdx !== -1
      ? token.slice(eqIdx + 1)
      : argv[i + 1] !== undefined && !argv[i + 1].startsWith("--") ? argv[++i] : undefined;

    if (key === "concurrency") {
      const n = rawValue !== undefined && /^\d+$/.test(rawValue) ? Number(rawValue) : NaN;
      if (!Number.isInteger(n) || n < MIN_BATCH_CONCURRENCY || n > MAX_BATCH_CONCURRENCY) {
        throw new BatchInputError(
          `Invalid "--concurrency" value${rawValue !== undefined ? ` "${redactDiagnostic(rawValue)}"` : ""}: expected an integer between ${MIN_BATCH_CONCURRENCY} and ${MAX_BATCH_CONCURRENCY}.`,
        );
      }
      concurrency = n;
    } else if (key === "fail-fast") {
      if (rawValue === undefined || rawValue === "true") failFast = true;
      else if (rawValue === "false") failFast = false;
      else throw new BatchInputError(`Invalid "--fail-fast" value "${redactDiagnostic(rawValue)}": expected "true" or "false".`);
    } else if (key === "file" || key === "in") {
      if (!rawValue) throw new BatchInputError(`Missing file path for "--${key}".`);
      if (filePath !== undefined && filePath !== rawValue) {
        throw new BatchInputError('Conflicting batch input flags: "--file" and "--in" specify different paths.');
      }
      filePath = rawValue;
    } else {
      throw new BatchInputError(`Unknown option "--${redactDiagnostic(key)}" for "batch". Accepted: --concurrency, --fail-fast, --file, --in.`);
    }
  }
  return { concurrency, failFast, filePath };
}

function appendBoundedLine(lines: string[], rawLine: string): void {
  const line = rawLine.endsWith("\r") ? rawLine.slice(0, -1) : rawLine;
  if (Buffer.byteLength(line, "utf8") > MAX_BATCH_LINE_BYTES) {
    throw new BatchInputError(`Batch line exceeds maximum size of ${MAX_BATCH_LINE_BYTES} bytes.`);
  }
  if (line.trim().length === 0) return;
  lines.push(line);
  if (lines.length > MAX_BATCH_ITEMS) {
    throw new BatchInputError(`Batch exceeds maximum of ${MAX_BATCH_ITEMS} items.`);
  }
}

function readBoundedFile(inputPath: string): string[] {
  const safePath = resolveLocalPath(inputPath, { mustExist: true });
  const nonBlockFlag =
    typeof fsConstants.O_NONBLOCK === "number" ? fsConstants.O_NONBLOCK : 0;
  const fd = openSync(safePath, fsConstants.O_RDONLY | nonBlockFlag);
  try {
    const stat = fstatSync(fd);
    if (!stat.isFile()) throw new BatchInputError("Batch input path must be a regular file.");
    if (stat.size > MAX_BATCH_BYTES) throw new BatchInputError(`Batch input exceeds maximum size of ${MAX_BATCH_BYTES} bytes.`);
    const buf = Buffer.allocUnsafe(MAX_BATCH_BYTES + 1);
    let offset = 0;
    while (offset <= MAX_BATCH_BYTES) {
      const n = readSync(fd, buf, offset, buf.length - offset, null);
      if (n === 0) break;
      offset += n;
      if (offset > MAX_BATCH_BYTES) throw new BatchInputError(`Batch input exceeds maximum size of ${MAX_BATCH_BYTES} bytes.`);
    }
    const lines: string[] = [];
    for (const rawLine of buf.subarray(0, offset).toString("utf8").split("\n")) appendBoundedLine(lines, rawLine);
    return lines;
  } finally {
    closeSync(fd);
  }
}

async function readBoundedStream(stream: AsyncIterable<string | Buffer | Uint8Array>): Promise<string[]> {
  const lines: string[] = [];
  const decoder = new StringDecoder("utf8");
  let totalBytes = 0;
  let pendingBytes = 0;
  let pending = "";

  const feed = (text: string) => {
    let start = 0;
    while (true) {
      const nlIdx = text.indexOf("\n", start);
      if (nlIdx === -1) {
        const tail = text.slice(start);
        pending += tail;
        pendingBytes += Buffer.byteLength(tail, "utf8");
        if (pendingBytes > MAX_BATCH_LINE_BYTES) throw new BatchInputError(`Batch line exceeds maximum size of ${MAX_BATCH_LINE_BYTES} bytes.`);
        return;
      }
      appendBoundedLine(lines, pending + text.slice(start, nlIdx));
      pending = "";
      pendingBytes = 0;
      start = nlIdx + 1;
    }
  };

  for await (const chunk of stream) {
    const buf = typeof chunk === "string" ? Buffer.from(chunk, "utf8") : Buffer.isBuffer(chunk) ? chunk : Buffer.from(chunk);
    totalBytes += buf.byteLength;
    if (totalBytes > MAX_BATCH_BYTES) throw new BatchInputError(`Batch input exceeds maximum size of ${MAX_BATCH_BYTES} bytes.`);
    feed(decoder.write(buf));
  }
  const rest = decoder.end();
  if (rest.length > 0) feed(rest);
  if (pending.length > 0) appendBoundedLine(lines, pending);
  return lines;
}

function parseNdjsonObjects(lines: readonly string[]): Record<string, unknown>[] {
  if (lines.length === 0) throw new BatchInputError("Batch input is empty: expected at least 1 NDJSON item.");
  return lines.map((line, idx) => {
    let parsed: unknown;
    try {
      parsed = JSON.parse(line);
    } catch (err) {
      throw new BatchInputError(`Malformed JSON on NDJSON line ${idx + 1}: ${redactDiagnostic(err instanceof Error ? err.message : String(err))}`);
    }
    if (!isPlainObject(parsed)) throw new BatchInputError(`NDJSON line ${idx + 1} must be a JSON object with a "tool" property.`);
    return parsed;
  });
}

function prepareBatchItem(index: number, rawObj: Record<string, unknown>, registry: ToolRegistry): PreparedItem {
  const safeId = typeof rawObj.id === "string" ? redactDiagnostic(rawObj.id) : undefined;
  const rawTool = typeof rawObj.tool === "string" ? rawObj.tool.trim() : "";
  const safeTool = rawTool ? redactDiagnostic(rawTool) : "";
  const invalid = (opts: Parameters<typeof createCliError>[0], id = safeId, tool = safeTool): PreparedItem => ({
    index, ...(id !== undefined ? { id } : {}), tool, valid: false, classified: createCliError(opts),
  });

  const unknownKeys = Object.keys(rawObj).filter((k) => !ALLOWED_ITEM_KEYS.has(k));
  if (unknownKeys.length > 0) {
    return invalid({ code: "INVALID_ARGS", message: `Unknown batch item property: ${unknownKeys.map((k) => `"${redactDiagnostic(k)}"`).join(", ")}. Allowed keys: "id", "tool", "args".`, tool: safeTool || undefined });
  }
  if (rawObj.id !== undefined && typeof rawObj.id !== "string") {
    return invalid({ code: "INVALID_ARGS", message: 'Batch item "id" must be a string when provided.', tool: safeTool || undefined }, undefined);
  }
  if (!rawTool) return invalid({ code: "INVALID_ARGS", message: 'Batch item requires a non-empty string "tool" property.' });
  if (rawTool === "batch") return invalid({ code: "INVALID_ARGS", message: 'Nested "batch" execution is not allowed.', tool: "batch" }, safeId, "batch");

  const toolDef = registry.tools.find((t) => t.name === rawTool);
  const handler = registry.handlers[rawTool];
  if (!toolDef || !handler) return invalid({ code: "UNKNOWN_TOOL", message: `Unknown tool: ${rawTool}`, tool: rawTool });

  const schemaHint = `Run "ods schema ${toolDef.name}" to inspect the accepted arguments.`;
  if (rawObj.args !== undefined && !isPlainObject(rawObj.args)) {
    return invalid({ code: "INVALID_ARGS", message: `Invalid "args" for "${toolDef.name}": expected a JSON object.`, hint: schemaHint, tool: toolDef.name }, safeId, toolDef.name);
  }
  const validation = validateToolArgs(toolDef, rawObj.args ?? {});
  if (!validation.valid) {
    return invalid({ code: "INVALID_ARGS", message: `Invalid arguments for "${toolDef.name}": ${validation.errors.join("; ")}`, hint: schemaHint, tool: toolDef.name }, safeId, toolDef.name);
  }
  return { index, ...(safeId !== undefined ? { id: safeId } : {}), tool: toolDef.name, valid: true, handler, args: validation.args };
}

function parseRedactedResult(rawResult: unknown): unknown {
  const redactedText = redactOutput(extractText(rawResult));
  try {
    return JSON.parse(redactedText);
  } catch {
    return redactedText;
  }
}

const makeLine = (
  item: { index: number; id?: string; tool: string },
  outcome: { ok: true; result: unknown } | { ok: false; classified: ClassifiedCliError },
): BatchItemResult => {
  const base = item.id !== undefined ? { index: item.index, id: item.id, tool: item.tool } : { index: item.index, tool: item.tool };
  return outcome.ok ? { ...base, ok: true, result: outcome.result } : { ...base, ok: false, error: outcome.classified.envelope.error };
};

export async function runBatchCommand(argv: string[], deps: BatchRunDeps): Promise<number> {
  let options: BatchOptions;
  let objects: Record<string, unknown>[];
  try {
    options = parseBatchOptions(argv);
    const lines = options.filePath ? readBoundedFile(options.filePath) : await readBoundedStream(deps.stdin);
    objects = parseNdjsonObjects(lines);
  } catch (error) {
    if (error instanceof BatchInputError) {
      return deps.emitBatchError(createCliError({ code: "INVALID_ARGS", message: error.message, hint: 'Pipe NDJSON lines like {"tool":"list_files","args":{"path":"/"}} to "ods batch".', tool: "batch" }));
    }
    if (error instanceof Error && /Local path does not exist:/i.test(error.message)) {
      return deps.emitBatchError(createCliError({ code: "NOT_FOUND", message: error.message, tool: "batch" }));
    }
    return deps.emitBatchError(classifyCliError(error, "batch"));
  }

  const prepared = objects.map((obj, idx) => prepareBatchItem(idx, obj, deps.registry));
  const hasRunnable = options.failFast ? prepared[0].valid : prepared.some((item) => item.valid);
  if (hasRunnable) {
    try {
      await deps.bootstrap();
    } catch (error) {
      return deps.emitBatchError(classifyCliError(error, "batch"));
    }
  }

  const completed = new Map<number, CompletedEntry>();
  let cursor = 0;
  let nextToEmit = 0;
  let stopped = false;
  let firstErrorExitCode: number | null = null;

  const writeEntry = (idx: number, entry: CompletedEntry) => {
    deps.stdout.write(JSON.stringify(entry.line) + "\n");
    if (entry.classified) {
      const { code, message } = entry.classified.envelope.error;
      deps.stderr.write(`Error [${code}] (item ${idx}): ${redactDiagnostic(message).replace(/\s*\r?\n\s*/g, " ").trim()}\n`);
      if (firstErrorExitCode === null) firstErrorExitCode = entry.exitCode;
    }
  };
  const flush = () => {
    while (completed.has(nextToEmit)) {
      const entry = completed.get(nextToEmit)!;
      completed.delete(nextToEmit);
      writeEntry(nextToEmit++, entry);
    }
  };
  const recordFail = (idx: number, item: { index: number; id?: string; tool: string }, classified: ClassifiedCliError) => {
    if (options.failFast) stopped = true;
    completed.set(idx, { line: makeLine(item, { ok: false, classified }), exitCode: classified.exitCode, classified });
  };

  const workers = Array.from({ length: Math.min(options.concurrency, prepared.length) }, async () => {
    while (true) {
      if (options.failFast && stopped) return;
      const idx = cursor++;
      if (idx >= prepared.length) return;
      const item = prepared[idx];
      if (!item.valid) {
        recordFail(idx, item, item.classified);
        flush();
        continue;
      }
      try {
        const result = await item.handler(item.args);
        if ((result as { isError?: boolean } | undefined)?.isError) {
          recordFail(idx, item, classifyToolErrorResult(item.tool, result));
        } else {
          completed.set(idx, { line: makeLine(item, { ok: true, result: parseRedactedResult(result) }), exitCode: CLI_EXIT_CODES.SUCCESS });
        }
      } catch (error) {
        recordFail(idx, item, classifyCliError(error, item.tool));
      }
      flush();
    }
  });

  await Promise.all(workers);
  for (const idx of [...completed.keys()].sort((a, b) => a - b)) {
    writeEntry(idx, completed.get(idx)!);
    completed.delete(idx);
  }
  return firstErrorExitCode ?? CLI_EXIT_CODES.SUCCESS;
}
