#!/usr/bin/env node

import { realpathSync } from "node:fs";
import { resolve } from "node:path";
import { fileURLToPath } from "node:url";

import { redactOutput } from "./utils/redaction.js";

/**
 * CLI adapter — exposes the same MCP tools as plain subcommands.
 * Usage:
 *   ods <tool-name> --arg=value [--json '{...}']
 *   ods batch [--concurrency=1..5] [--fail-fast] [--file <path>]
 *   ods list
 *   ods schema <tool-name>
 *   ods auth
 */

import { bootstrap } from "./core/bootstrap.js";
import { getToolRegistry } from "./tools/registry.js";
import { parseArgsDetailed, buildArgs, extractText } from "./cli/args.js";
import { runAuthSetup } from "./cli/auth-command.js";
import { runBatchCommand } from "./cli/batch.js";
import { validateToolArgs } from "./cli/validate.js";
import {
  CLI_EXIT_CODES,
  type ClassifiedCliError,
  classifyCliError,
  classifyToolErrorResult,
  createCliError,
  formatCliStderrLine,
  serializeCliErrorEnvelope,
} from "./cli/errors.js";

export interface CliDependencies {
  getToolRegistry: typeof getToolRegistry;
  bootstrap: typeof bootstrap;
  runAuthSetup: typeof runAuthSetup;
  stdin: AsyncIterable<string | Buffer | Uint8Array>;
  stdout: Pick<NodeJS.WriteStream, "write">;
  stderr: Pick<NodeJS.WriteStream, "write">;
}

function printUsage(stderr: Pick<NodeJS.WriteStream, "write">): void {
  stderr.write(
    [
      "Usage:",
      "  ods <tool-name> --key=value [--key value] [--json '<payload>']",
      "  ods batch [--concurrency=1..5] [--fail-fast] [--file <path>]",
      "  ods list              List all available tools",
      "  ods schema <tool>     Print JSON schema for a tool",
      "  ods auth              (disabled — client credentials come from the environment)",
      "  ods help              Print this message",
      "",
    ].join("\n"),
  );
}

function emitCliError(
  streams: Pick<CliDependencies, "stdout" | "stderr">,
  classified: ClassifiedCliError,
): number {
  streams.stdout.write(serializeCliErrorEnvelope(classified.envelope) + "\n");
  streams.stderr.write(formatCliStderrLine(classified.envelope));
  return classified.exitCode;
}

export async function runCli(
  argv: string[],
  overrides?: Partial<CliDependencies>,
): Promise<number> {
  const deps: CliDependencies = {
    getToolRegistry,
    bootstrap,
    runAuthSetup,
    stdin: process.stdin,
    stdout: process.stdout,
    stderr: process.stderr,
    ...overrides,
  };
  const fail = (opts: Parameters<typeof createCliError>[0]) =>
    emitCliError(deps, createCliError(opts));
  let activeTool: string | undefined;

  try {
    const [command, ...rest] = argv;
    const registry = deps.getToolRegistry();

    if (!command) {
      printUsage(deps.stderr);
      return fail({
        code: "INVALID_ARGS",
        message: "Missing command. Specify a tool name or subcommand.",
        hint: 'Run "ods help" or "ods list" to see available commands.',
      });
    }

    if (command === "help" || command === "--help" || command === "-h") {
      printUsage(deps.stderr);
      return CLI_EXIT_CODES.SUCCESS;
    }

    if (command === "list") {
      for (const tool of registry.tools) {
        deps.stdout.write(`${tool.name}\t${tool.description ?? ""}\n`);
      }
      return CLI_EXIT_CODES.SUCCESS;
    }

    if (command === "schema") {
      const name = rest[0];
      if (!name) {
        return fail({
          code: "INVALID_ARGS",
          message: 'Missing tool name for "schema".',
          hint: 'Run "ods list" to see available tools.',
        });
      }
      const tool = registry.tools.find((t) => t.name === name);
      if (!tool) {
        return fail({
          code: "UNKNOWN_TOOL",
          message: `Unknown tool: ${name}`,
          tool: name,
        });
      }
      deps.stdout.write(JSON.stringify(tool.inputSchema, null, 2) + "\n");
      return CLI_EXIT_CODES.SUCCESS;
    }

    if (command === "auth") {
      await deps.runAuthSetup();
      return CLI_EXIT_CODES.SUCCESS;
    }

    if (command === "batch") {
      activeTool = "batch";
      return await runBatchCommand(rest, {
        registry,
        bootstrap: deps.bootstrap,
        stdin: deps.stdin,
        stdout: deps.stdout,
        stderr: deps.stderr,
        emitBatchError: (classified) => emitCliError(deps, classified),
      });
    }

    const tool = registry.tools.find((t) => t.name === command);
    const handler = registry.handlers[command];
    if (!tool || !handler) {
      return fail({
        code: "UNKNOWN_TOOL",
        message: `Unknown tool: ${command}`,
        tool: command,
      });
    }
    activeTool = tool.name;

    let rawFlagValues: Map<string, string>;
    let rawArgs: Record<string, unknown>;
    try {
      const detailed = parseArgsDetailed(rest);
      rawFlagValues = detailed.rawFlagValues;
      rawFlagValues.delete("json");
      rawArgs = buildArgs(detailed.parsed);
    } catch (error) {
      return fail({
        code: "INVALID_ARGS",
        message: error instanceof Error ? error.message : String(error),
        hint: `Run "ods schema ${tool.name}" to inspect the accepted arguments.`,
        tool: tool.name,
      });
    }

    const validation = validateToolArgs(tool, rawArgs, { rawFlagValues });
    if (!validation.valid) {
      return fail({
        code: "INVALID_ARGS",
        message: `Invalid arguments for "${tool.name}": ${validation.errors.join("; ")}`,
        hint: `Run "ods schema ${tool.name}" to inspect the accepted arguments.`,
        tool: tool.name,
      });
    }

    await deps.bootstrap();
    const result = await handler(validation.args);

    if ((result as { isError?: boolean } | undefined)?.isError) {
      return emitCliError(deps, classifyToolErrorResult(tool.name, result));
    }

    const text = extractText(result);
    deps.stdout.write(redactOutput(text) + "\n");
    return CLI_EXIT_CODES.SUCCESS;
  } catch (error) {
    return emitCliError(deps, classifyCliError(error, activeTool));
  }
}

export function isCliMainModule(
  moduleUrl: string,
  argvPath = process.argv[1],
): boolean {
  if (!argvPath) return false;
  const modulePath = resolve(fileURLToPath(moduleUrl));
  const entryPath = resolve(argvPath);
  if (modulePath === entryPath) return true;
  try {
    return realpathSync(modulePath) === realpathSync(entryPath);
  } catch {
    return false;
  }
}

if (isCliMainModule(import.meta.url)) {
  runCli(process.argv.slice(2))
    .then((code) => {
      if (code !== CLI_EXIT_CODES.SUCCESS) process.exit(code);
    })
    .catch((error) => {
      const code = emitCliError(
        { stdout: process.stdout, stderr: process.stderr },
        classifyCliError(error),
      );
      process.exit(code);
    });
}
