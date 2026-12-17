#!/usr/bin/env node

import { realpathSync } from "node:fs";
import { resolve } from "node:path";
import { fileURLToPath } from "node:url";

import { redactOutput, redactDiagnostic } from "./utils/redaction.js";

/**
 * CLI adapter — exposes the same MCP tools as plain subcommands.
 * Usage:
 *   ods <tool-name> --arg=value [--json '{...}']
 *   ods list
 *   ods schema <tool-name>
 *   ods auth
 */

import { bootstrap } from "./core/bootstrap.js";
import { getToolRegistry } from "./tools/registry.js";
import { createUserFriendlyError } from "./graph/error-handler.js";
import { parseArgsDetailed, buildArgs, extractText } from "./cli/args.js";
import { runAuthSetup } from "./cli/auth-command.js";
import { formatValidationErrors, validateToolArgs } from "./cli/validate.js";

export interface CliDependencies {
  getToolRegistry: typeof getToolRegistry;
  bootstrap: typeof bootstrap;
  runAuthSetup: typeof runAuthSetup;
  stdout: Pick<NodeJS.WriteStream, "write">;
  stderr: Pick<NodeJS.WriteStream, "write">;
}

function printUsage(stderr: Pick<NodeJS.WriteStream, "write">): void {
  stderr.write(
    [
      "Usage:",
      "  ods <tool-name> --key=value [--key value] [--json '<payload>']",
      "  ods list              List all available tools",
      "  ods schema <tool>     Print JSON schema for a tool",
      "  ods auth              (disabled — client credentials come from the environment)",
      "  ods help              Print this message",
      "",
    ].join("\n"),
  );
}

export async function runCli(
  argv: string[],
  overrides?: Partial<CliDependencies>,
): Promise<number> {
  const deps: CliDependencies = {
    getToolRegistry,
    bootstrap,
    runAuthSetup,
    stdout: process.stdout,
    stderr: process.stderr,
    ...overrides,
  };

  const [command, ...rest] = argv;
  const registry = deps.getToolRegistry();

  if (
    !command ||
    command === "help" ||
    command === "--help" ||
    command === "-h"
  ) {
    printUsage(deps.stderr);
    return command ? 0 : 1;
  }

  if (command === "list") {
    for (const tool of registry.tools) {
      deps.stdout.write(`${tool.name}\t${tool.description ?? ""}\n`);
    }
    return 0;
  }

  if (command === "schema") {
    const name = rest[0];
    const tool = registry.tools.find((t) => t.name === name);
    if (!tool) {
      deps.stderr.write(`Unknown tool: ${redactDiagnostic(name)}\n`);
      return 1;
    }
    deps.stdout.write(JSON.stringify(tool.inputSchema, null, 2) + "\n");
    return 0;
  }

  if (command === "auth") {
    await deps.runAuthSetup();
    return 0;
  }

  const tool = registry.tools.find((t) => t.name === command);
  const handler = registry.handlers[command];
  if (!tool || !handler) {
    deps.stderr.write(
      `Unknown tool: ${redactDiagnostic(command)}\nTry: ods list\n`,
    );
    return 1;
  }

  const { parsed, rawFlagValues } = parseArgsDetailed(rest);
  rawFlagValues.delete("json");
  const rawArgs = buildArgs(parsed);
  const validation = validateToolArgs(tool, rawArgs, { rawFlagValues });
  if (!validation.valid) {
    deps.stderr.write(
      formatValidationErrors(tool.name, validation.errors) + "\n",
    );
    return 2;
  }

  await deps.bootstrap();
  const result = await handler(validation.args);

  const text = extractText(result);
  deps.stdout.write(redactOutput(text) + "\n");

  return (result as { isError?: boolean } | undefined)?.isError ? 2 : 0;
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
      if (code !== 0) process.exit(code);
    })
    .catch((error) => {
      process.stderr.write(`Error: ${createUserFriendlyError(error)}\n`);
      process.exit(1);
    });
}
