import test from "node:test";
import assert from "node:assert/strict";
import { spawnSync } from "node:child_process";
import { resolve } from "node:path";

import {
  CLI_EXIT_CODES,
  classifyCliError,
  classifyToolErrorResult,
  createCliError,
  exitCodeForError,
  formatCliStderrLine,
  serializeCliErrorEnvelope,
  type CliErrorCode,
  type CliErrorEnvelope,
} from "../cli/errors.js";
import { runCli } from "../cli.js";
import { GraphApiError } from "../graph/error-handler.js";
import { jsonTextErrorResponse, toolErrorResponse } from "../graph/contracts.js";
import { MAX_RETRY_AFTER_SECONDS } from "../graph/client.js";
import { downloadFile, listFiles, uploadFile } from "../tools/files/index.js";

const FAKE_SECRET = ["fictional", "secret", "value", "42"].join("-");
const FAKE_JWT_SIG = Buffer.from(["fictional", "sig", "part"].join("-")).toString(
  "base64url",
);
const FAKE_JWT = [
  Buffer.from(JSON.stringify({ alg: "HS256", typ: "JWT" })).toString("base64url"),
  Buffer.from(JSON.stringify({ sub: "fictional-app" })).toString("base64url"),
  FAKE_JWT_SIG,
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

function parseErrorStdout(stdout: string): CliErrorEnvelope {
  const parsed = JSON.parse(stdout) as CliErrorEnvelope;
  assert.equal(parsed.ok, false);
  assert.equal(typeof parsed.error.code, "string");
  assert.equal(typeof parsed.error.message, "string");
  assert.equal(typeof parsed.error.retryable, "boolean");
  return parsed;
}

// --- Exit code constants & fail-closed normalization ---

test("CLI_EXIT_CODES exposes semantic exit codes for every error code", () => {
  assert.equal(CLI_EXIT_CODES.SUCCESS, 0);
  assert.equal(CLI_EXIT_CODES.INTERNAL_ERROR, 1);
  assert.equal(CLI_EXIT_CODES.INVALID_ARGS, 2);
  assert.equal(CLI_EXIT_CODES.UNKNOWN_TOOL, 2);
  assert.equal(CLI_EXIT_CODES.PATH_OUTSIDE_ROOT, 2);
  assert.equal(CLI_EXIT_CODES.TOOL_ERROR, 2);
  assert.equal(CLI_EXIT_CODES.AUTH_ERROR, 3);
  assert.equal(CLI_EXIT_CODES.PERMISSION_DENIED, 3);
  assert.equal(CLI_EXIT_CODES.NOT_FOUND, 4);
  assert.equal(CLI_EXIT_CODES.RATE_LIMITED, 5);
  assert.equal(CLI_EXIT_CODES.TRANSIENT_ERROR, 5);

  const allCodes: CliErrorCode[] = [
    "INVALID_ARGS",
    "UNKNOWN_TOOL",
    "PATH_OUTSIDE_ROOT",
    "AUTH_ERROR",
    "PERMISSION_DENIED",
    "NOT_FOUND",
    "RATE_LIMITED",
    "TRANSIENT_ERROR",
    "TOOL_ERROR",
    "INTERNAL_ERROR",
  ];
  for (const code of allCodes) {
    assert.equal(exitCodeForError(code), CLI_EXIT_CODES[code]);
  }
});

test("unknown runtime error code fails closed to INTERNAL_ERROR (exit 1)", () => {
  const created = createCliError({
    code: "SECRET_INJECTED_CODE" as CliErrorCode,
    message: "unexpected",
  });
  assert.equal(created.envelope.error.code, "INTERNAL_ERROR");
  assert.equal(created.exitCode, CLI_EXIT_CODES.INTERNAL_ERROR);
});

// --- Deterministic classification of all 10 error codes ---

test("classifies PATH_OUTSIDE_ROOT (MCP_LOCAL_FILE_ROOT and symlink escape) with hint and exit 2", () => {
  for (const msg of [
    "Local path is outside MCP_LOCAL_FILE_ROOT (/srv/sandbox). Set MCP_LOCAL_FILE_ROOT explicitly for trusted file access.",
    "Local path resolves outside MCP_LOCAL_FILE_ROOT (/srv/sandbox). Refusing symlink escape.",
  ]) {
    const res = classifyCliError(new Error(msg), "download_file");
    assert.equal(res.exitCode, CLI_EXIT_CODES.PATH_OUTSIDE_ROOT);
    assert.equal(res.envelope.error.code, "PATH_OUTSIDE_ROOT");
    assert.equal(res.envelope.error.retryable, false);
    assert.equal(res.envelope.error.tool, "download_file");
    assert.match(res.envelope.error.hint ?? "", /MCP_LOCAL_FILE_ROOT/);
  }
});

test("classifies AUTH_ERROR (401, MSAL, missing secret, Graph auth error) with exit 3", () => {
  const cases: unknown[] = [
    new GraphApiError(
      { error: { code: "InvalidAuthenticationToken", message: "Expired credentials" } },
      "list_files",
      401,
    ),
    { name: "ClientAuthError", errorCode: "invalid_client", errorMessage: "AADSTS700016: Application not found" },
    new Error("Missing Microsoft Graph client secret. Set MICROSOFT_GRAPH_CLIENT_SECRET (see README > Configuration)."),
    new Error("Missing MICROSOFT_GRAPH_CLIENT_ID. Set MICROSOFT_GRAPH_TENANT_ID."),
    new Error("ods auth is disabled: it would need to persist a delegated token."),
  ];
  for (const err of cases) {
    const res = classifyCliError(err, "list_files");
    assert.equal(res.exitCode, CLI_EXIT_CODES.AUTH_ERROR);
    assert.equal(res.envelope.error.code, "AUTH_ERROR");
    assert.equal(res.envelope.error.retryable, false);
  }
});

test("classifies PERMISSION_DENIED (403, AccessDenied) with exit 3", () => {
  const err = new GraphApiError(
    { error: { code: "AccessDenied", message: "Insufficient privileges" } },
    "list_files",
    403,
  );
  const res = classifyCliError(err, "list_files");
  assert.equal(res.exitCode, CLI_EXIT_CODES.PERMISSION_DENIED);
  assert.equal(res.envelope.error.code, "PERMISSION_DENIED");
  assert.equal(res.envelope.error.statusCode, 403);
  assert.equal(res.envelope.error.retryable, false);
});

test("classifies NOT_FOUND (404, ItemNotFound) with exit 4", () => {
  const err = new GraphApiError(
    { error: { code: "ItemNotFound", message: "The resource could not be found." } },
    "get_file_metadata",
    404,
  );
  const res = classifyCliError(err, "get_file_metadata");
  assert.equal(res.exitCode, CLI_EXIT_CODES.NOT_FOUND);
  assert.equal(res.envelope.error.code, "NOT_FOUND");
  assert.equal(res.envelope.error.statusCode, 404);
  assert.equal(res.envelope.error.retryable, false);
});

test("classifies RATE_LIMITED (429) with retryAfterSeconds and exit 5", () => {
  const axios429 = {
    isAxiosError: true,
    response: {
      status: 429,
      headers: { "Retry-After": "12" },
      data: { error: { code: "TooManyRequests", message: "Request throttled" } },
    },
  };
  const wrapped = new GraphApiError(axios429, "list_files");
  const res = classifyCliError(wrapped, "list_files");
  assert.equal(res.exitCode, CLI_EXIT_CODES.RATE_LIMITED);
  assert.equal(res.envelope.error.code, "RATE_LIMITED");
  assert.equal(res.envelope.error.statusCode, 429);
  assert.equal(res.envelope.error.retryAfterSeconds, 12);
  assert.equal(res.envelope.error.retryable, true);

  // Huge Retry-After is clamped safely to MAX_RETRY_AFTER_SECONDS.
  const huge = classifyCliError(
    { statusCode: 429, retryAfterSeconds: 999999, message: "Rate limit" },
    "list_files",
  );
  assert.equal(huge.envelope.error.retryAfterSeconds, MAX_RETRY_AFTER_SECONDS);

  // Invalid retryAfterSeconds values are omitted from the envelope.
  for (const invalidRetryAfter of [
    0,
    -5,
    Number.NaN,
    Number.POSITIVE_INFINITY,
    Number.NEGATIVE_INFINITY,
    "not-a-number",
    "0",
    "-10",
  ]) {
    const direct = createCliError({
      code: "RATE_LIMITED",
      message: "Throttled",
      retryAfterSeconds: invalidRetryAfter as unknown as number,
    });
    assert.equal(
      "retryAfterSeconds" in direct.envelope.error,
      false,
      `expected retryAfterSeconds omitted for createCliError(${String(invalidRetryAfter)})`,
    );

    const classified = classifyCliError(
      {
        statusCode: 429,
        retryAfterSeconds: invalidRetryAfter,
        headers: { "Retry-After": invalidRetryAfter },
        message: "Throttled",
      },
      "list_files",
    );
    assert.equal(classified.envelope.error.code, "RATE_LIMITED");
    assert.equal(
      "retryAfterSeconds" in classified.envelope.error,
      false,
      `expected retryAfterSeconds omitted for classifyCliError(${String(invalidRetryAfter)})`,
    );
  }
});

test("extractRetryAfter handles cyclic originalError graphs (depth >= 2) without overflowing stack", () => {
  const errA: Record<string, unknown> = {
    statusCode: 429,
    message: "TooManyRequests",
  };
  const errB: Record<string, unknown> = {
    message: "nested cause",
    originalError: errA,
  };
  errA.originalError = errB;

  const resNoHint = classifyCliError(errA, "list_files");
  assert.equal(resNoHint.envelope.error.code, "RATE_LIMITED");
  assert.equal("retryAfterSeconds" in resNoHint.envelope.error, false);

  const errC: Record<string, unknown> = {
    statusCode: 429,
    message: "Request throttled, Retry-After: 9",
  };
  const errD: Record<string, unknown> = { originalError: errC };
  const errE: Record<string, unknown> = { originalError: errD };
  errC.originalError = errE;

  const resWithTextFallback = classifyCliError(errC, "list_files");
  assert.equal(resWithTextFallback.envelope.error.code, "RATE_LIMITED");
  assert.equal(resWithTextFallback.envelope.error.retryAfterSeconds, 9);
});

test("maps HTTP 507 InsufficientStorage to TOOL_ERROR (exit 2) and prioritizes 404 over message regexes", () => {
  const graph507 = new GraphApiError(
    { error: { code: "InsufficientStorage", message: "HTTP 507 storage quota exceeded" } },
    "upload_file",
    507,
  );
  const res507 = classifyCliError(graph507, "upload_file");
  assert.equal(res507.exitCode, CLI_EXIT_CODES.TOOL_ERROR);
  assert.equal(res507.envelope.error.code, "TOOL_ERROR");
  assert.equal(res507.envelope.error.statusCode, 507);
  assert.equal(res507.envelope.error.retryable, false);

  const plain507 = classifyCliError(
    { statusCode: 507, message: "HTTP 507 Insufficient Storage" },
    "upload_file",
  );
  assert.equal(plain507.exitCode, CLI_EXIT_CODES.TOOL_ERROR);
  assert.equal(plain507.envelope.error.code, "TOOL_ERROR");
  assert.equal(plain507.envelope.error.retryable, false);

  const toolResult507 = classifyToolErrorResult(
    "upload_file",
    toolErrorResponse("upload_file", graph507),
  );
  assert.equal(toolResult507.exitCode, CLI_EXIT_CODES.TOOL_ERROR);
  assert.equal(toolResult507.envelope.error.code, "TOOL_ERROR");

  // Authoritative HTTP 404 must classify as NOT_FOUND even if the path/message
  // contains words that match permission, auth, or throttling regexes.
  for (const msg of [
    "Item '/Forbidden/report.txt' not found",
    "Item '/AccessDenied/report.txt' not found",
    "Item '/Unauthenticated/report.txt' not found",
    "Item '/TooManyRequests/report.txt' not found",
  ]) {
    const err404 = new GraphApiError(
      { error: { code: "ItemNotFound", message: msg } },
      "download_file",
      404,
    );
    const classified = classifyCliError(err404, "download_file");
    assert.equal(classified.exitCode, CLI_EXIT_CODES.NOT_FOUND, msg);
    assert.equal(classified.envelope.error.code, "NOT_FOUND", msg);
    assert.equal(classified.envelope.error.statusCode, 404, msg);
  }
});

test("classifies TRANSIENT_ERROR (5xx, ECONNRESET, ETIMEDOUT, ENOTFOUND, EAI_AGAIN) with exit 5", () => {
  const cases: unknown[] = [
    new GraphApiError({ error: { code: "ServiceUnavailable", message: "Upstream unavailable" } }, "list_files", 503),
    new GraphApiError({ error: { code: "GatewayTimeout", message: "Gateway timeout" } }, "list_files", 504),
    Object.assign(new Error("read ECONNRESET"), { code: "ECONNRESET" }),
    Object.assign(new Error("connect ETIMEDOUT"), { code: "ETIMEDOUT" }),
    Object.assign(new Error("getaddrinfo ENOTFOUND graph.microsoft.com"), { code: "ENOTFOUND" }),
    Object.assign(new Error("getaddrinfo EAI_AGAIN graph.microsoft.com"), { code: "EAI_AGAIN" }),
    new Error("timeout of 30000ms exceeded"),
  ];
  for (const err of cases) {
    const res = classifyCliError(err, "list_files");
    assert.equal(res.exitCode, CLI_EXIT_CODES.TRANSIENT_ERROR);
    assert.equal(res.envelope.error.code, "TRANSIENT_ERROR");
    assert.equal(res.envelope.error.retryable, true);
  }
});

test("classifies TOOL_ERROR (Graph 400/validation) with exit 2 and INTERNAL_ERROR with exit 1", () => {
  const badReq = new GraphApiError(
    { error: { code: "BadRequest", message: "Invalid filter clause" } },
    "list_files",
    400,
  );
  const toolErr = classifyCliError(badReq, "list_files");
  assert.equal(toolErr.exitCode, CLI_EXIT_CODES.TOOL_ERROR);
  assert.equal(toolErr.envelope.error.code, "TOOL_ERROR");
  assert.equal(toolErr.envelope.error.statusCode, 400);
  assert.equal(toolErr.envelope.error.retryable, false);

  const internal = classifyCliError(new TypeError("Unexpected null dereference"), "list_files");
  assert.equal(internal.exitCode, CLI_EXIT_CODES.INTERNAL_ERROR);
  assert.equal(internal.envelope.error.code, "INTERNAL_ERROR");
  assert.equal(internal.envelope.error.retryable, false);
});

// --- Classification of MCP { isError: true } tool envelopes ---

test("classifyToolErrorResult inspects MCP toolErrorResponse and jsonTextErrorResponse payloads", () => {
  const outsideRoot = classifyToolErrorResult(
    "download_file",
    toolErrorResponse(
      "download_file",
      new Error("Local path is outside MCP_LOCAL_FILE_ROOT (/srv/data)."),
    ),
  );
  assert.equal(outsideRoot.exitCode, 2);
  assert.equal(outsideRoot.envelope.error.code, "PATH_OUTSIDE_ROOT");
  assert.match(outsideRoot.envelope.error.hint ?? "", /MCP_LOCAL_FILE_ROOT/);

  const notFound = classifyToolErrorResult(
    "list_files",
    toolErrorResponse(
      "list_files",
      new GraphApiError({ error: { code: "ItemNotFound", message: "Missing folder" } }, undefined, 404),
    ),
  );
  assert.equal(notFound.exitCode, 4);
  assert.equal(notFound.envelope.error.code, "NOT_FOUND");
  assert.equal(notFound.envelope.error.statusCode, 404);

  const rateLimited = classifyToolErrorResult(
    "list_files",
    jsonTextErrorResponse({
      error: { code: "TooManyRequests", message: "Slow down", statusCode: 429, retryAfterSeconds: 7 },
    }),
  );
  assert.equal(rateLimited.exitCode, 5);
  assert.equal(rateLimited.envelope.error.code, "RATE_LIMITED");
  assert.equal(rateLimited.envelope.error.retryAfterSeconds, 7);

  const pathPrep = classifyToolErrorResult(
    "upload_file",
    jsonTextErrorResponse({
      success: false,
      error: "Path preparation failed",
      details: "Invalid segment",
    }),
  );
  assert.equal(pathPrep.exitCode, 2);
  assert.equal(pathPrep.envelope.error.code, "TOOL_ERROR");
  assert.match(pathPrep.envelope.error.message, /Path preparation failed: Invalid segment/);

  const plainText403 = classifyToolErrorResult("list_files", {
    isError: true,
    content: [{ type: "text", text: "HTTP 403 AccessDenied on /drives/acme" }],
  });
  assert.equal(plainText403.exitCode, 3);
  assert.equal(plainText403.envelope.error.code, "PERMISSION_DENIED");
});

// --- Redaction across stdout JSON and stderr summary ---

test("redacts secrets, bearer tokens, JWTs, signed URLs, and cursors in stdout JSON and stderr", () => {
  const signedUrl = `https://contoso.sharepoint.com/sites/acme/doc.pdf?sig=${FAKE_SECRET}&sv=2026`;
  const cursor = `https://graph.microsoft.com/v1.0/drives/acme/root/children?$skiptoken=${FAKE_SECRET}`;
  const created = createCliError({
    code: "AUTH_ERROR",
    message: `Authorization: Bearer ${FAKE_SECRET}\nJWT ${FAKE_JWT}\nURL ${signedUrl}\nCursor ${cursor}`,
    hint: `client_secret=${FAKE_SECRET}`,
    tool: `tool ${FAKE_JWT}`,
    statusCode: 401,
  });

  const jsonText = serializeCliErrorEnvelope(created.envelope);
  const stderrLine = formatCliStderrLine(created.envelope);

  // Valid JSON with preserved allowlisted error code (not masked to "***").
  const parsed = parseErrorStdout(jsonText);
  assert.equal(parsed.error.code, "AUTH_ERROR");
  assert.equal(parsed.error.statusCode, 401);

  for (const output of [jsonText, stderrLine]) {
    assert.ok(!output.includes(FAKE_SECRET), "must not leak raw secret");
    assert.ok(!output.includes(FAKE_JWT_SIG), "must not leak JWT signature");
    assert.ok(output.includes("***"));
  }
  assert.ok(jsonText.includes("https://contoso.sharepoint.com/sites/acme/doc.pdf?***"));
  assert.match(stderrLine, /^Error \[AUTH_ERROR\]: .+\n$/);
  assert.equal(stderrLine.split("\n").length, 2, "stderr summary must be a single line");
});

// --- Full runCli() in-process flows ---

test("runCli emits structured JSON stdout and short stderr for CLI errors and preserves success paths", async () => {
  const registry = {
    profile: "core" as const,
    disabledTools: [] as string[],
    tools: [listFiles, downloadFile, uploadFile],
    handlers: {
      list_files: async () => ({
        content: [{ type: "text", text: JSON.stringify({ items: [{ name: "a.txt" }] }) }],
      }),
      download_file: async () =>
        toolErrorResponse(
          "download_file",
          new Error("Local path is outside MCP_LOCAL_FILE_ROOT (/srv/root)."),
        ),
      upload_file: async () => {
        throw new TypeError("Simulated unexpected bug");
      },
    },
  };

  // 1. No args -> usage on stderr + INVALID_ARGS envelope on stdout (exit 2)
  {
    const stdout = makeStream();
    const stderr = makeStream();
    const code = await runCli([], {
      getToolRegistry: () => registry,
      stdout: stdout.stream,
      stderr: stderr.stream,
    });
    assert.equal(code, 2);
    const env = parseErrorStdout(stdout.read());
    assert.equal(env.error.code, "INVALID_ARGS");
    assert.match(stderr.read(), /Usage:/);
    assert.match(stderr.read(), /Error \[INVALID_ARGS\]:/);
  }

  // 2. help / list / valid schema keep exit 0 without regressions
  {
    const stdout = makeStream();
    const stderr = makeStream();
    assert.equal(
      await runCli(["help"], { getToolRegistry: () => registry, stdout: stdout.stream, stderr: stderr.stream }),
      0,
    );
    assert.equal(stdout.read(), "");
    assert.match(stderr.read(), /Usage:/);
  }
  {
    const stdout = makeStream();
    const stderr = makeStream();
    assert.equal(
      await runCli(["list"], { getToolRegistry: () => registry, stdout: stdout.stream, stderr: stderr.stream }),
      0,
    );
    assert.match(stdout.read(), /list_files\t/);
    assert.equal(stderr.read(), "");
  }
  {
    const stdout = makeStream();
    const stderr = makeStream();
    assert.equal(
      await runCli(["schema", "list_files"], { getToolRegistry: () => registry, stdout: stdout.stream, stderr: stderr.stream }),
      0,
    );
    assert.equal(JSON.parse(stdout.read()).type, "object");
    assert.equal(stderr.read(), "");
  }

  // 3. schema <unknown> -> UNKNOWN_TOOL (exit 2)
  {
    const stdout = makeStream();
    const stderr = makeStream();
    const code = await runCli(["schema", "no_such_tool"], {
      getToolRegistry: () => registry,
      stdout: stdout.stream,
      stderr: stderr.stream,
    });
    assert.equal(code, 2);
    const env = parseErrorStdout(stdout.read());
    assert.equal(env.error.code, "UNKNOWN_TOOL");
    assert.equal(env.error.tool, "no_such_tool");
    assert.match(stderr.read(), /^Error \[UNKNOWN_TOOL\]: Unknown tool: no_such_tool\n$/);
  }

  // 4. invalid --json payload -> INVALID_ARGS (exit 2) before bootstrap
  {
    let bootstrapCalls = 0;
    const stdout = makeStream();
    const stderr = makeStream();
    const code = await runCli(["list_files", "--json", "{broken"], {
      getToolRegistry: () => registry,
      bootstrap: async () => { bootstrapCalls++; },
      stdout: stdout.stream,
      stderr: stderr.stream,
    });
    assert.equal(code, 2);
    assert.equal(bootstrapCalls, 0);
    const env = parseErrorStdout(stdout.read());
    assert.equal(env.error.code, "INVALID_ARGS");
    assert.equal(env.error.tool, "list_files");
    assert.match(env.error.message, /Invalid --json payload/);
    assert.match(stderr.read(), /^Error \[INVALID_ARGS\]:/);
  }

  // 5. handler { isError: true } -> PATH_OUTSIDE_ROOT (exit 2)
  {
    const stdout = makeStream();
    const stderr = makeStream();
    const code = await runCli(["download_file", "--path=/Docs/a.txt", "--out=/etc/passwd"], {
      getToolRegistry: () => registry,
      bootstrap: async () => {},
      stdout: stdout.stream,
      stderr: stderr.stream,
    });
    assert.equal(code, 2);
    const env = parseErrorStdout(stdout.read());
    assert.equal(env.error.code, "PATH_OUTSIDE_ROOT");
    assert.equal(env.error.tool, "download_file");
    assert.match(env.error.hint ?? "", /MCP_LOCAL_FILE_ROOT/);
    assert.match(stderr.read(), /^Error \[PATH_OUTSIDE_ROOT\]:/);
  }

  // 6. handler throwing unexpected error -> INTERNAL_ERROR (exit 1)
  {
    const stdout = makeStream();
    const stderr = makeStream();
    const code = await runCli(["upload_file", "--in=./a.txt", "--path=/Docs/a.txt"], {
      getToolRegistry: () => registry,
      bootstrap: async () => {},
      stdout: stdout.stream,
      stderr: stderr.stream,
    });
    assert.equal(code, 1);
    const env = parseErrorStdout(stdout.read());
    assert.equal(env.error.code, "INTERNAL_ERROR");
    assert.equal(env.error.tool, "upload_file");
    assert.match(stderr.read(), /^Error \[INTERNAL_ERROR\]: Simulated unexpected bug\n$/);
  }

  // 7. bootstrap auth failure -> AUTH_ERROR (exit 3)
  {
    const stdout = makeStream();
    const stderr = makeStream();
    const code = await runCli(["list_files", "--path=/"], {
      getToolRegistry: () => registry,
      bootstrap: async () => {
        throw new Error("Missing Microsoft Graph client secret. Set MICROSOFT_GRAPH_CLIENT_SECRET.");
      },
      stdout: stdout.stream,
      stderr: stderr.stream,
    });
    assert.equal(code, 3);
    const env = parseErrorStdout(stdout.read());
    assert.equal(env.error.code, "AUTH_ERROR");
    assert.equal(env.error.tool, "list_files");
    assert.match(stderr.read(), /^Error \[AUTH_ERROR\]:/);
  }

  // 8. success path preserves original JSON stdout verbatim (exit 0)
  {
    const stdout = makeStream();
    const stderr = makeStream();
    const code = await runCli(["list_files", "--path=/"], {
      getToolRegistry: () => registry,
      bootstrap: async () => {},
      stdout: stdout.stream,
      stderr: stderr.stream,
    });
    assert.equal(code, 0);
    assert.equal(stderr.read(), "");
    assert.deepEqual(JSON.parse(stdout.read()), { items: [{ name: "a.txt" }] });
  }
});

// --- Subprocess end-to-end checks ---

test("CLI subprocess returns structured redacted JSON and semantic exit codes", () => {
  const cliPath = resolve("build/cli.js");
  const baseEnv = { PATH: process.env.PATH ?? "", MCP_TOOL_PROFILE: "core" };

  // Unknown tool with secret canary -> exit 2, redacted stdout JSON and stderr
  const unknown = spawnSync(
    process.execPath,
    [cliPath, `Bearer ${FAKE_SECRET}`],
    { encoding: "utf8", env: baseEnv },
  );
  assert.equal(unknown.status, 2);
  const unknownEnv = parseErrorStdout(unknown.stdout);
  assert.equal(unknownEnv.error.code, "UNKNOWN_TOOL");
  assert.ok(!unknown.stdout.includes(FAKE_SECRET));
  assert.ok(!unknown.stderr.includes(FAKE_SECRET));
  assert.match(unknown.stderr, /^Error \[UNKNOWN_TOOL\]:/);

  // Invalid --json payload -> exit 2, INVALID_ARGS
  const badJson = spawnSync(
    process.execPath,
    [cliPath, "list_files", "--json", "[1,2,3]"],
    { encoding: "utf8", env: baseEnv },
  );
  assert.equal(badJson.status, 2);
  const badJsonEnv = parseErrorStdout(badJson.stdout);
  assert.equal(badJsonEnv.error.code, "INVALID_ARGS");
  assert.equal(badJsonEnv.error.tool, "list_files");

  // Missing env credentials on valid command -> exit 3, AUTH_ERROR
  const missingCreds = spawnSync(
    process.execPath,
    [cliPath, "list_files", "--path=/"],
    { encoding: "utf8", env: baseEnv },
  );
  assert.equal(missingCreds.status, 3);
  const credsEnv = parseErrorStdout(missingCreds.stdout);
  assert.equal(credsEnv.error.code, "AUTH_ERROR");
  assert.equal(credsEnv.error.tool, "list_files");
  assert.match(missingCreds.stderr, /^Error \[AUTH_ERROR\]:/);

  // ods auth -> exit 3, AUTH_ERROR
  const authCmd = spawnSync(
    process.execPath,
    [cliPath, "auth"],
    { encoding: "utf8", env: baseEnv },
  );
  assert.equal(authCmd.status, 3);
  const authEnv = parseErrorStdout(authCmd.stdout);
  assert.equal(authEnv.error.code, "AUTH_ERROR");
  assert.match(authCmd.stderr, /^Error \[AUTH_ERROR\]:/);
});
