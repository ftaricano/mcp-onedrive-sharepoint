import test from "node:test";
import assert from "node:assert/strict";
import { spawnSync } from "node:child_process";
import { mkdirSync, mkdtempSync, rmSync, symlinkSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join, resolve } from "node:path";
import { Readable } from "node:stream";

import { runCli } from "../cli.js";
import {
  MAX_BATCH_BYTES,
  MAX_BATCH_ITEMS,
  MAX_BATCH_LINE_BYTES,
  type BatchItemResult,
} from "../cli/batch.js";
import { CLI_EXIT_CODES, type CliErrorEnvelope } from "../cli/errors.js";
import { jsonTextResponse, toolErrorResponse } from "../graph/contracts.js";
import { GraphApiError } from "../graph/error-handler.js";
import { downloadFile, listFiles } from "../tools/files/index.js";
import { type ToolRegistry } from "../tools/registry.js";

const FAKE_SECRET = ["fictional", "batch", "secret", "99"].join("-");
const FAKE_JWT = [
  Buffer.from(JSON.stringify({ alg: "HS256", typ: "JWT" })).toString("base64url"),
  Buffer.from(JSON.stringify({ sub: "fictional-batch-app" })).toString("base64url"),
  Buffer.from(["fictional", "sig", "batch"].join("-")).toString("base64url"),
].join(".");

function makeStream() {
  let buffer = "";
  return {
    stream: {
      write(chunk: string | Uint8Array): boolean {
        buffer += typeof chunk === "string" ? chunk : chunk.toString();
        return true;
      },
    },
    read: () => buffer,
  };
}

function makeStdin(lines: string[] | string): Readable {
  const payload = Array.isArray(lines) ? lines.join("\n") + "\n" : lines;
  return Readable.from([payload]);
}

function parseNdjson(stdout: string): BatchItemResult[] {
  return stdout
    .trim()
    .split("\n")
    .filter(Boolean)
    .map((line) => JSON.parse(line) as BatchItemResult);
}

function parseErrorEnvelope(stdout: string): CliErrorEnvelope {
  const parsed = JSON.parse(stdout) as CliErrorEnvelope;
  assert.equal(parsed.ok, false);
  return parsed;
}

function makeRegistry(handlers: ToolRegistry["handlers"]): ToolRegistry {
  return {
    profile: "core",
    disabledTools: [],
    tools: [listFiles, downloadFile],
    handlers,
  };
}

test("ods batch executes valid NDJSON items reusing a single bootstrap/auth instance and resolving aliases", async () => {
  let bootstrapCalls = 0;
  const receivedArgs: Array<{ tool: string; args: Record<string, unknown> }> = [];

  const registry = makeRegistry({
    list_files: async (args) => {
      receivedArgs.push({ tool: "list_files", args });
      return jsonTextResponse({ path: args.path, itemCount: 1 });
    },
    download_file: async (args) => {
      receivedArgs.push({ tool: "download_file", args });
      return jsonTextResponse({ fileId: args.fileId, outputPath: args.outputPath });
    },
  });

  const stdout = makeStream();
  const stderr = makeStream();
  const code = await runCli(["batch", "--concurrency=2"], {
    getToolRegistry: () => registry,
    bootstrap: async () => {
      bootstrapCalls++;
    },
    stdin: makeStdin([
      JSON.stringify({ id: "req-1", tool: "list_files", args: { path: "/Docs" } }),
      "",
      JSON.stringify({ id: "req-2", tool: "download_file", args: { id: "item-42", out: "./report.pdf" } }),
      JSON.stringify({ tool: "list_files", args: { path: "/Archive" } }),
    ]),
    stdout: stdout.stream,
    stderr: stderr.stream,
  });

  assert.equal(code, CLI_EXIT_CODES.SUCCESS);
  assert.equal(bootstrapCalls, 1);
  assert.equal(stderr.read(), "");

  const results = parseNdjson(stdout.read());
  assert.equal(results.length, 3);
  assert.deepEqual(results.map((r) => r.index), [0, 1, 2]);
  assert.equal(results[0].ok, true);
  assert.equal(results[0].id, "req-1");
  assert.deepEqual(results[0].ok && results[0].result, { path: "/Docs", itemCount: 1 });
  assert.equal(results[1].ok, true);
  assert.equal(results[1].id, "req-2");
  assert.deepEqual(results[1].ok && results[1].result, { fileId: "item-42", outputPath: "./report.pdf" });
  assert.equal("id" in results[2], false);
  assert.deepEqual(receivedArgs[1], {
    tool: "download_file",
    args: { fileId: "item-42", outputPath: "./report.pdf" },
  });
});

test("ods batch isolates per-item errors, redacts secrets on success and failure, and returns semantic exit code", async () => {
  let bootstrapCalls = 0;
  const registry = makeRegistry({
    list_files: async (args) => {
      if (args.path === "/missing") {
        return toolErrorResponse(
          "list_files",
          new GraphApiError(
            {
              error: {
                code: "ItemNotFound",
                message: `Not found Authorization: Bearer ${FAKE_JWT} https://contoso.sharepoint.com/f?sig=${FAKE_SECRET}`,
              },
            },
            "list_files",
            404,
          ),
        );
      }
      return jsonTextResponse({
        path: args.path,
        downloadUrl: `https://contoso.sharepoint.com/file.pdf?tempauth=${FAKE_SECRET}`,
        access_token: FAKE_JWT,
      });
    },
  });

  const stdout = makeStream();
  const stderr = makeStream();
  const code = await runCli(["batch", "--concurrency", "2"], {
    getToolRegistry: () => registry,
    bootstrap: async () => {
      bootstrapCalls++;
    },
    stdin: makeStdin([
      JSON.stringify({ id: "ok-1", tool: "list_files", args: { path: "/ok" } }),
      JSON.stringify({ id: `err-Bearer ${FAKE_JWT}`, tool: "list_files", args: { path: "/missing" } }),
      JSON.stringify({ id: "ok-2", tool: "list_files", args: { path: "/still-runs" } }),
    ]),
    stdout: stdout.stream,
    stderr: stderr.stream,
  });

  assert.equal(code, CLI_EXIT_CODES.NOT_FOUND);
  assert.equal(bootstrapCalls, 1);

  const rawStdout = stdout.read();
  const rawStderr = stderr.read();
  assert.ok(!rawStdout.includes(FAKE_SECRET), "stdout must redact signed URL secret");
  assert.ok(!rawStdout.includes(FAKE_JWT), "stdout must redact JWT token");
  assert.ok(!rawStderr.includes(FAKE_SECRET), "stderr must redact signed URL secret");
  assert.ok(!rawStderr.includes(FAKE_JWT), "stderr must redact JWT token");

  const results = parseNdjson(rawStdout);
  assert.equal(results.length, 3);
  assert.equal(results[0].ok, true);
  assert.equal(results[1].ok, false);
  if (!results[1].ok) {
    assert.equal(results[1].error.code, "NOT_FOUND");
    assert.equal(results[1].error.statusCode, 404);
    assert.equal(results[1].error.tool, "list_files");
  }
  assert.equal(results[2].ok, true);
});

test("ods batch respects bounded concurrency limit and rejects out-of-range --concurrency values", async () => {
  let active = 0;
  let peak = 0;
  const registry = makeRegistry({
    list_files: async (args) => {
      active++;
      peak = Math.max(peak, active);
      await new Promise((r) => setTimeout(r, 15));
      active--;
      return jsonTextResponse({ path: args.path });
    },
  });

  const okOut = makeStream();
  const okErr = makeStream();
  const okCode = await runCli(["batch", "--concurrency=2"], {
    getToolRegistry: () => registry,
    bootstrap: async () => {},
    stdin: makeStdin(
      Array.from({ length: 6 }, (_, i) =>
        JSON.stringify({ id: `c-${i}`, tool: "list_files", args: { path: `/p${i}` } }),
      ),
    ),
    stdout: okOut.stream,
    stderr: okErr.stream,
  });
  assert.equal(okCode, CLI_EXIT_CODES.SUCCESS);
  assert.ok(peak <= 2, `peak concurrency ${peak} must not exceed 2`);
  assert.equal(parseNdjson(okOut.read()).length, 6);

  let bootstrapCalls = 0;
  for (const invalidArgv of [
    ["batch", "--concurrency=0"],
    ["batch", "--concurrency=-1"],
    ["batch", "--concurrency=6"],
    ["batch", "--concurrency=2.5"],
    ["batch", "--concurrency=abc"],
    ["batch", "--concurrency"],
    ["batch", "--unknown=1"],
    ["batch", "extra-positional"],
    ["batch", "--fail-fast=yes"],
  ]) {
    const out = makeStream();
    const err = makeStream();
    const code = await runCli(invalidArgv, {
      getToolRegistry: () => registry,
      bootstrap: async () => {
        bootstrapCalls++;
      },
      stdin: makeStdin([JSON.stringify({ tool: "list_files" })]),
      stdout: out.stream,
      stderr: err.stream,
    });
    assert.equal(code, CLI_EXIT_CODES.INVALID_ARGS, `expected INVALID_ARGS for ${invalidArgv.join(" ")}`);
    const env = parseErrorEnvelope(out.read());
    assert.equal(env.error.code, "INVALID_ARGS");
  }
  assert.equal(bootstrapCalls, 0);
});

test("ods batch fails closed on MAX_BATCH_ITEMS, MAX_BATCH_LINE_BYTES, MAX_BATCH_BYTES, and empty stdin", async () => {
  let bootstrapCalls = 0;
  let handlerCalls = 0;
  const registry = makeRegistry({
    list_files: async () => {
      handlerCalls++;
      return jsonTextResponse({});
    },
  });

  const cases: Array<{ name: string; input: string }> = [
    { name: "empty", input: "   \n\n  " },
    {
      name: "over MAX_BATCH_ITEMS",
      input: Array.from({ length: MAX_BATCH_ITEMS + 1 }, () => '{"tool":"list_files"}').join("\n"),
    },
    {
      name: "over MAX_BATCH_LINE_BYTES",
      input: JSON.stringify({ tool: "list_files", args: { path: "a".repeat(MAX_BATCH_LINE_BYTES + 10) } }),
    },
    {
      name: "over MAX_BATCH_BYTES",
      input: Array.from(
        { length: 20 },
        () => JSON.stringify({ tool: "list_files", args: { path: "b".repeat(Math.ceil(MAX_BATCH_BYTES / 18)) } }),
      ).join("\n"),
    },
  ];

  for (const tc of cases) {
    const out = makeStream();
    const err = makeStream();
    const code = await runCli(["batch"], {
      getToolRegistry: () => registry,
      bootstrap: async () => {
        bootstrapCalls++;
      },
      stdin: makeStdin(tc.input),
      stdout: out.stream,
      stderr: err.stream,
    });
    assert.equal(code, CLI_EXIT_CODES.INVALID_ARGS, `case ${tc.name}`);
    const env = parseErrorEnvelope(out.read());
    assert.equal(env.error.code, "INVALID_ARGS", `case ${tc.name}`);
  }
  assert.equal(bootstrapCalls, 0);
  assert.equal(handlerCalls, 0);
});

test("ods batch rejects malformed NDJSON lines before bootstrapping or running any tool", async () => {
  let bootstrapCalls = 0;
  let handlerCalls = 0;
  const registry = makeRegistry({
    list_files: async () => {
      handlerCalls++;
      return jsonTextResponse({});
    },
  });

  for (const badInput of [
    '{"tool":"list_files"}\n{broken json',
    '{"tool":"list_files"}\n["not","an","object"]',
    "42",
  ]) {
    const out = makeStream();
    const err = makeStream();
    const code = await runCli(["batch"], {
      getToolRegistry: () => registry,
      bootstrap: async () => {
        bootstrapCalls++;
      },
      stdin: makeStdin(badInput),
      stdout: out.stream,
      stderr: err.stream,
    });
    assert.equal(code, CLI_EXIT_CODES.INVALID_ARGS);
    assert.equal(parseErrorEnvelope(out.read()).error.code, "INVALID_ARGS");
  }
  assert.equal(bootstrapCalls, 0);
  assert.equal(handlerCalls, 0);
});

test("ods batch refuses nested batch tool, unknown tools, and invalid item schemas before bootstrap", async () => {
  let bootstrapCalls = 0;
  const registry = makeRegistry({
    list_files: async () => jsonTextResponse({}),
  });

  const out = makeStream();
  const err = makeStream();
  const code = await runCli(["batch"], {
    getToolRegistry: () => registry,
    bootstrap: async () => {
      bootstrapCalls++;
    },
    stdin: makeStdin([
      JSON.stringify({ id: "nest", tool: "batch", args: {} }),
      JSON.stringify({ id: "unk", tool: "delete_item", args: { itemId: "1" } }),
      JSON.stringify({ id: "bad-arg", tool: "list_files", args: { limt: 5 } }),
      JSON.stringify({ id: "bad-key", tool: "list_files", arguments: {} }),
    ]),
    stdout: out.stream,
    stderr: err.stream,
  });

  assert.equal(code, CLI_EXIT_CODES.INVALID_ARGS);
  assert.equal(bootstrapCalls, 0, "bootstrap must not run when all items fail pre-validation");

  const results = parseNdjson(out.read());
  assert.equal(results.length, 4);
  assert.equal(results[0].ok, false);
  if (!results[0].ok) {
    assert.equal(results[0].error.code, "INVALID_ARGS");
    assert.match(results[0].error.message, /Nested "batch"/);
  }
  assert.equal(results[1].ok, false);
  if (!results[1].ok) assert.equal(results[1].error.code, "UNKNOWN_TOOL");
  assert.equal(results[2].ok, false);
  if (!results[2].ok) {
    assert.equal(results[2].error.code, "INVALID_ARGS");
    assert.match(results[2].error.message, /Did you mean "--limit"/);
  }
  assert.equal(results[3].ok, false);
  if (!results[3].ok) assert.equal(results[3].error.code, "INVALID_ARGS");
});

test("ods batch --fail-fast stops launching remaining items after first failure", async () => {
  const executed: string[] = [];
  const registry = makeRegistry({
    list_files: async (args) => {
      executed.push(String(args.path));
      if (args.path === "/boom") {
        throw new GraphApiError({ error: { code: "AccessDenied", message: "Forbidden" } }, "list_files", 403);
      }
      return jsonTextResponse({ path: args.path });
    },
  });

  const out = makeStream();
  const err = makeStream();
  const code = await runCli(["batch", "--concurrency=1", "--fail-fast"], {
    getToolRegistry: () => registry,
    bootstrap: async () => {},
    stdin: makeStdin([
      JSON.stringify({ id: "1", tool: "list_files", args: { path: "/ok" } }),
      JSON.stringify({ id: "2", tool: "list_files", args: { path: "/boom" } }),
      JSON.stringify({ id: "3", tool: "list_files", args: { path: "/never-runs" } }),
    ]),
    stdout: out.stream,
    stderr: err.stream,
  });

  assert.equal(code, CLI_EXIT_CODES.PERMISSION_DENIED);
  assert.deepEqual(executed, ["/ok", "/boom"]);
  const results = parseNdjson(out.read());
  assert.equal(results.length, 2);
  assert.equal(results[0].ok, true);
  assert.equal(results[1].ok, false);
});

test("ods batch --file respects MCP_LOCAL_FILE_ROOT and rejects escapes/symlinks", async () => {
  const rootDir = mkdtempSync(join(tmpdir(), "ods-batch-root-"));
  const outsideDir = mkdtempSync(join(tmpdir(), "ods-batch-outside-"));
  const prevRoot = process.env.MCP_LOCAL_FILE_ROOT;

  try {
    process.env.MCP_LOCAL_FILE_ROOT = rootDir;
    const allowedFile = join(rootDir, "jobs.ndjson");
    const outsideFile = join(outsideDir, "secret.ndjson");
    const escapeLink = join(rootDir, "escape.ndjson");
    writeFileSync(allowedFile, JSON.stringify({ id: "f1", tool: "list_files", args: { path: "/Docs" } }) + "\n");
    writeFileSync(outsideFile, JSON.stringify({ tool: "list_files" }) + "\n");
    symlinkSync(outsideFile, escapeLink);

    const registry = makeRegistry({
      list_files: async (args) => jsonTextResponse({ path: args.path }),
    });

    const okOut = makeStream();
    const okErr = makeStream();
    const okCode = await runCli(["batch", `--file=${allowedFile}`], {
      getToolRegistry: () => registry,
      bootstrap: async () => {},
      stdin: makeStdin(""),
      stdout: okOut.stream,
      stderr: okErr.stream,
    });
    assert.equal(okCode, CLI_EXIT_CODES.SUCCESS);
    assert.equal(parseNdjson(okOut.read()).length, 1);

    for (const badPath of [outsideFile, escapeLink]) {
      const out = makeStream();
      const err = makeStream();
      const code = await runCli(["batch", "--in", badPath], {
        getToolRegistry: () => registry,
        bootstrap: async () => {},
        stdin: makeStdin(""),
        stdout: out.stream,
        stderr: err.stream,
      });
      assert.equal(code, CLI_EXIT_CODES.PATH_OUTSIDE_ROOT);
      assert.equal(parseErrorEnvelope(out.read()).error.code, "PATH_OUTSIDE_ROOT");
    }

    // Rejects non-regular files (directories and, on POSIX, FIFOs without blocking via O_NONBLOCK).
    const subDir = join(rootDir, "not-a-file");
    mkdirSync(subDir);
    {
      const out = makeStream();
      const err = makeStream();
      const code = await runCli(["batch", `--file=${subDir}`], {
        getToolRegistry: () => registry,
        bootstrap: async () => {},
        stdin: makeStdin(""),
        stdout: out.stream,
        stderr: err.stream,
      });
      assert.equal(code, CLI_EXIT_CODES.INVALID_ARGS);
      const env = parseErrorEnvelope(out.read());
      assert.equal(env.error.code, "INVALID_ARGS");
      assert.match(env.error.message, /regular file/i);
    }

    if (process.platform !== "win32") {
      const fifoPath = join(rootDir, "jobs.fifo");
      const mkfifo = spawnSync("mkfifo", [fifoPath], { encoding: "utf8" });
      if (mkfifo.status === 0) {
        const out = makeStream();
        const err = makeStream();
        const code = await runCli(["batch", `--file=${fifoPath}`], {
          getToolRegistry: () => registry,
          bootstrap: async () => {},
          stdin: makeStdin(""),
          stdout: out.stream,
          stderr: err.stream,
        });
        assert.equal(code, CLI_EXIT_CODES.INVALID_ARGS);
        const env = parseErrorEnvelope(out.read());
        assert.equal(env.error.code, "INVALID_ARGS");
        assert.match(env.error.message, /regular file/i);
      }
    }
  } finally {
    if (prevRoot === undefined) delete process.env.MCP_LOCAL_FILE_ROOT;
    else process.env.MCP_LOCAL_FILE_ROOT = prevRoot;
    rmSync(rootDir, { recursive: true, force: true });
    rmSync(outsideDir, { recursive: true, force: true });
  }
});

test("ods batch subprocess handles stdin end-to-end without credentials", () => {
  const cliPath = resolve("build/cli.js");
  const nestedRes = spawnSync(process.execPath, [cliPath, "batch"], {
    input: JSON.stringify({ id: "n1", tool: "batch", args: {} }) + "\n",
    encoding: "utf8",
    env: { PATH: process.env.PATH, NODE_ENV: "test" },
  });
  assert.equal(nestedRes.status, CLI_EXIT_CODES.INVALID_ARGS);
  const lines = parseNdjson(nestedRes.stdout);
  assert.equal(lines.length, 1);
  assert.equal(lines[0].ok, false);
  if (!lines[0].ok) assert.equal(lines[0].error.code, "INVALID_ARGS");

  const badRes = spawnSync(process.execPath, [cliPath, "batch", "--concurrency=9"], {
    input: JSON.stringify({ tool: "list_files" }) + "\n",
    encoding: "utf8",
    env: { PATH: process.env.PATH, NODE_ENV: "test" },
  });
  assert.equal(badRes.status, CLI_EXIT_CODES.INVALID_ARGS);
  assert.equal(parseErrorEnvelope(badRes.stdout).error.code, "INVALID_ARGS");
});
