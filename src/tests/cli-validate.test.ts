import test from "node:test";
import assert from "node:assert/strict";
import { execFileSync } from "node:child_process";
import { resolve } from "node:path";

import {
  createFolder,
  downloadFile,
  getFileMetadata,
  listFiles,
  searchFiles,
  shareItem,
  uploadFile,
} from "../tools/files/index.js";
import {
  createListItem,
  deleteListItem,
  getListItem,
  updateListItem,
} from "../tools/sharepoint/index.js";
import { versionManagement } from "../tools/advanced/analytics.js";
import { syncFolder } from "../tools/advanced/sync.js";
import { healthCheck } from "../tools/utils/index.js";
import { resolveCliAliases } from "../cli/aliases.js";
import {
  formatValidationErrors,
  validateToolArgs,
  type ToolSchemaTarget,
} from "../cli/validate.js";
import { runCli } from "../cli.js";

const FAKE_JWT_SIGNATURE = Buffer.from(
  ["fictional", "signature"].join("-"),
).toString("base64url");
const FAKE_JWT = [
  Buffer.from(JSON.stringify({ alg: "HS256", typ: "JWT" })).toString(
    "base64url",
  ),
  Buffer.from(JSON.stringify({ sub: "fictional-user" })).toString("base64url"),
  FAKE_JWT_SIGNATURE,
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

// --- Alias resolution ---

test("aliases map --path, --in, and --file for upload_file and sync_folder", () => {
  const uploadIn = validateToolArgs(uploadFile, {
    in: "./report.txt",
    path: "/Docs/report.txt",
  });
  assert.equal(uploadIn.valid, true);
  assert.deepEqual(uploadIn.args, {
    localPath: "./report.txt",
    remotePath: "/Docs/report.txt",
  });

  const uploadFileFlag = validateToolArgs(uploadFile, {
    file: "./report.txt",
    path: "/Docs/report.txt",
  });
  assert.equal(uploadFileFlag.valid, true);
  assert.deepEqual(uploadFileFlag.args, {
    localPath: "./report.txt",
    remotePath: "/Docs/report.txt",
  });

  const sync = validateToolArgs(syncFolder, {
    in: "./local-dir",
    path: "/RemoteDir",
  });
  assert.equal(sync.valid, true);
  assert.deepEqual(sync.args, {
    localPath: "./local-dir",
    remotePath: "/RemoteDir",
  });
});

test("aliases map --path, --id, and --out for download_file", () => {
  const byPath = validateToolArgs(downloadFile, {
    path: "/Docs/report.xlsx",
    out: "./out/report.xlsx",
  });
  assert.equal(byPath.valid, true);
  assert.deepEqual(byPath.args, {
    filePath: "/Docs/report.xlsx",
    outputPath: "./out/report.xlsx",
  });

  const byId = validateToolArgs(downloadFile, {
    id: "item-42",
    out: "./out/report.xlsx",
  });
  assert.equal(byId.valid, true);
  assert.deepEqual(byId.args, {
    fileId: "item-42",
    outputPath: "./out/report.xlsx",
  });
});

test("aliases map --path and --id for get_file_metadata", () => {
  const byPath = validateToolArgs(getFileMetadata, {
    path: "/Docs/report.xlsx",
  });
  assert.equal(byPath.valid, true);
  assert.deepEqual(byPath.args, { itemPath: "/Docs/report.xlsx" });

  const byId = validateToolArgs(getFileMetadata, {
    id: "item-99",
  });
  assert.equal(byId.valid, true);
  assert.deepEqual(byId.args, { itemId: "item-99" });
});

test("aliases map --path to parentPath for create_folder", () => {
  const res = validateToolArgs(createFolder, {
    name: "Q1",
    path: "/Finance",
  });
  assert.equal(res.valid, true);
  assert.deepEqual(res.args, {
    name: "Q1",
    parentPath: "/Finance",
  });
});

test("preserves --path intact when schema already declares path (list_files)", () => {
  const res = validateToolArgs(listFiles, {
    path: "/Shared Documents",
    site: "acme",
  });
  assert.equal(res.valid, true);
  assert.deepEqual(res.args, {
    path: "/Shared Documents",
    site: "acme",
  });
});

test("does not apply aliases when target schema lacks canonical property", () => {
  const res = validateToolArgs(healthCheck, {
    path: "/Docs",
    id: "123",
    out: "./x",
    in: "./y",
  });
  assert.equal(res.valid, false);
  assert.equal(res.errors.length, 4);
  assert.match(res.errors[0], /Unknown argument "--path"/);
});

test("rejects conflicting alias and canonical key with different values", () => {
  const res = validateToolArgs(uploadFile, {
    path: "/Docs/a.txt",
    remotePath: "/Docs/b.txt",
    in: "./a.txt",
    file: "./b.txt",
  });
  assert.equal(res.valid, false);
  assert.equal(res.errors.length, 2);
  assert.match(res.errors[0], /Conflicting arguments for "--remotePath"/);
  assert.match(res.errors[1], /Conflicting arguments for "--localPath"/);
});

test("accepts alias and canonical key when values are identical", () => {
  const res = validateToolArgs(uploadFile, {
    path: "/Docs/a.txt",
    remotePath: "/Docs/a.txt",
    in: "./a.txt",
    file: "./a.txt",
    localPath: "./a.txt",
  });
  assert.equal(res.valid, true);
  assert.deepEqual(res.args, {
    remotePath: "/Docs/a.txt",
    localPath: "./a.txt",
  });
});

// --- Unknown flags and suggestions ---

test("rejects unknown argument with typo or case-insensitive suggestion", () => {
  const typo = validateToolArgs(listFiles, { limti: 10 });
  assert.equal(typo.valid, false);
  assert.match(
    typo.errors[0],
    /Unknown argument "--limti"\. Did you mean "--limit"\?/,
  );

  const wrongCase = validateToolArgs(listFiles, { SITEID: "site-1" });
  assert.equal(wrongCase.valid, false);
  assert.match(
    wrongCase.errors[0],
    /Unknown argument "--SITEID"\. Did you mean "--siteId"\?/,
  );
});

test("rejects unknown argument without suggestion when no property is close", () => {
  const res = validateToolArgs(listFiles, { completelyBogus: "x" });
  assert.equal(res.valid, false);
  assert.equal(res.errors.length, 1);
  assert.equal(res.errors[0], 'Unknown argument "--completelyBogus"');
});

// --- Required fields, basic types, and enum ---

test("rejects missing required arguments", () => {
  const res = validateToolArgs(uploadFile, { site: "acme" });
  assert.equal(res.valid, false);
  assert.deepEqual(res.errors, [
    'Missing required argument "--localPath"',
    'Missing required argument "--remotePath"',
  ]);
});

test("validates basic JSON Schema types including integer, array, and object", () => {
  const integerTool: ToolSchemaTarget = {
    name: "sample_tool",
    inputSchema: {
      properties: {
        count: { type: "integer" },
        ratio: { type: "number" },
        label: { type: "string" },
        enabled: { type: "boolean" },
        tags: { type: "array" },
        meta: { type: "object" },
      },
      required: ["count"],
    },
  };

  const valid = validateToolArgs(integerTool, {
    count: 3,
    ratio: 1.5,
    label: "ok",
    enabled: false,
    tags: ["a", "b"],
    meta: { key: "val" },
  });
  assert.equal(valid.valid, true);

  const invalid = validateToolArgs(integerTool, {
    count: 3.14,
    ratio: "not-a-number",
    label: 42,
    enabled: "yes",
    tags: "single",
    meta: ["not-object"],
  });
  assert.equal(invalid.valid, false);
  assert.equal(invalid.errors.length, 6);
  assert.match(invalid.errors[0], /"--count": expected integer, got number/);
  assert.match(invalid.errors[1], /"--ratio": expected number, got string/);
  assert.match(invalid.errors[2], /"--label": expected string, got number/);
  assert.match(invalid.errors[3], /"--enabled": expected boolean, got string/);
  assert.match(invalid.errors[4], /"--tags": expected array, got string/);
  assert.match(invalid.errors[5], /"--meta": expected object, got array/);

  const badSearch = validateToolArgs(searchFiles, {
    query: "budget",
    fileTypes: "xlsx",
    limit: "ten",
  });
  assert.equal(badSearch.valid, false);
  assert.equal(badSearch.errors.length, 2);

  const badListItem = validateToolArgs(createListItem, {
    listId: "list-1",
    fields: "Title=Hello",
  });
  assert.equal(badListItem.valid, false);
  assert.match(badListItem.errors[0], /"--fields": expected object/);
});

test("validates enum values and rejects disallowed values", () => {
  const ok = validateToolArgs(uploadFile, {
    localPath: "./a.txt",
    remotePath: "/Docs/a.txt",
    retryPolicy: "single-attempt",
    conflictBehavior: "replace",
  });
  assert.equal(ok.valid, true);

  const bad = validateToolArgs(uploadFile, {
    localPath: "./a.txt",
    remotePath: "/Docs/a.txt",
    retryPolicy: "aggressive",
  });
  assert.equal(bad.valid, false);
  assert.match(
    bad.errors[0],
    /Invalid value for "--retryPolicy": "aggressive" is not allowed\. Expected one of: "default", "single-attempt"/,
  );
});

// --- Redaction in validation errors ---

test("redacts tokens, JWTs, signed URLs, and sensitive fields in validation errors", () => {
  const bearerErr = validateToolArgs(uploadFile, {
    localPath: "./a.txt",
    remotePath: "/Docs/a.txt",
    retryPolicy: "Bearer super-secret-token-value",
  });
  assert.equal(bearerErr.valid, false);
  assert.doesNotMatch(bearerErr.errors[0], /super-secret-token-value/);
  assert.match(bearerErr.errors[0], /Bearer \*\*\*/);

  const jwtErr = validateToolArgs(listFiles, {
    limit: FAKE_JWT,
  });
  assert.equal(jwtErr.valid, false);
  assert.doesNotMatch(jwtErr.errors[0], new RegExp(FAKE_JWT_SIGNATURE));
  assert.match(jwtErr.errors[0], /\*\*\*/);

  const signedUrlErr = validateToolArgs(listFiles, {
    limit: "https://contoso.sharepoint.com/sites/acme/file.pdf?sig=mysecret&sv=2024",
  });
  assert.equal(signedUrlErr.valid, false);
  assert.doesNotMatch(signedUrlErr.errors[0], /mysecret/);
  assert.match(
    signedUrlErr.errors[0],
    /https:\/\/contoso\.sharepoint\.com\/sites\/acme\/file\.pdf\?\*\*\*/,
  );

  const passwordErr = validateToolArgs(shareItem, {
    itemId: "item-1",
    password: 987654321,
  });
  assert.equal(passwordErr.valid, false);
  assert.doesNotMatch(passwordErr.errors[0], /987654321/);
  assert.match(passwordErr.errors[0], /\*\*\*/);

  const conflictSecret = resolveCliAliases("upload_file", uploadFile.inputSchema, {
    path: `Bearer secret-one`,
    remotePath: FAKE_JWT,
  });
  assert.equal(conflictSecret.errors.length, 1);
  assert.doesNotMatch(conflictSecret.errors[0], /secret-one/);
  assert.doesNotMatch(conflictSecret.errors[0], new RegExp(FAKE_JWT_SIGNATURE));
});

test("formatValidationErrors cites tool name and ods schema command", () => {
  const formatted = formatValidationErrors("upload_file", [
    'Missing required argument "--localPath"',
  ]);
  assert.match(formatted, /Invalid arguments for "upload_file":/);
  assert.match(formatted, /ods schema upload_file/);
});

// --- CLI integration: validation runs before bootstrap() ---

test("CLI exits with code 2 on validation failure without calling bootstrap or handler", async () => {
  let bootstrapCalls = 0;
  let handlerCalls = 0;
  const stdout = makeStream();
  const stderr = makeStream();

  const exitCode = await runCli(
    ["upload_file", "--in=./a.txt", "--unknownFlag=foo"],
    {
      getToolRegistry: () => ({
        profile: "core",
        disabledTools: [],
        tools: [uploadFile],
        handlers: {
          upload_file: async () => {
            handlerCalls++;
            return { content: [{ type: "text", text: '{"ok":true}' }] };
          },
        },
      }),
      bootstrap: async () => {
        bootstrapCalls++;
      },
      stdout: stdout.stream,
      stderr: stderr.stream,
    },
  );

  assert.equal(exitCode, 2);
  assert.equal(bootstrapCalls, 0);
  assert.equal(handlerCalls, 0);
  const envelope = JSON.parse(stdout.read());
  assert.equal(envelope.ok, false);
  assert.equal(envelope.error.code, "INVALID_ARGS");
  assert.equal(envelope.error.retryable, false);
  assert.equal(envelope.error.tool, "upload_file");
  assert.match(envelope.error.message, /Invalid arguments for "upload_file":/);
  assert.match(envelope.error.message, /Unknown argument "--unknownFlag"/);
  assert.match(envelope.error.message, /Missing required argument "--remotePath"/);
  assert.match(envelope.error.hint, /ods schema upload_file/);
  assert.match(
    stderr.read(),
    /^Error \[INVALID_ARGS\]: Invalid arguments for "upload_file":/,
  );
  assert.match(stderr.read(), /Unknown argument "--unknownFlag"/);
  assert.match(stderr.read(), /Missing required argument "--remotePath"/);
});

test("CLI passes resolved aliases to handler and preserves JSON stdout on success", async () => {
  let bootstrapCalls = 0;
  let receivedArgs: Record<string, unknown> | undefined;
  const stdout = makeStream();
  const stderr = makeStream();

  const exitCode = await runCli(
    ["upload_file", "--in=./doc.txt", "--path=/Docs/doc.txt"],
    {
      getToolRegistry: () => ({
        profile: "core",
        disabledTools: [],
        tools: [uploadFile],
        handlers: {
          upload_file: async (args) => {
            receivedArgs = args;
            return {
              content: [{ type: "text", text: JSON.stringify({ ok: true }) }],
            };
          },
        },
      }),
      bootstrap: async () => {
        bootstrapCalls++;
      },
      stdout: stdout.stream,
      stderr: stderr.stream,
    },
  );

  assert.equal(exitCode, 0);
  assert.equal(bootstrapCalls, 1);
  assert.deepEqual(receivedArgs, {
    localPath: "./doc.txt",
    remotePath: "/Docs/doc.txt",
  });
  assert.equal(stderr.read(), "");
  assert.deepEqual(JSON.parse(stdout.read()), { ok: true });
});

test("CLI subprocess fails closed with exit code 2 before auth when env credentials are absent", () => {
  const cliPath = resolve("build/cli.js");
  let exitStatus: number | null = null;
  let stdoutText = "";
  let stderrText = "";

  try {
    execFileSync(
      process.execPath,
      [cliPath, "upload_file", "--in=./doc.txt", "--retryPolicy=invalid"],
      {
        env: { PATH: process.env.PATH ?? "" },
        encoding: "utf8",
        stdio: ["ignore", "pipe", "pipe"],
      },
    );
  } catch (err: unknown) {
    const e = err as { status?: number; stdout?: string; stderr?: string };
    exitStatus = e.status ?? null;
    stdoutText = e.stdout ?? "";
    stderrText = e.stderr ?? "";
  }

  assert.equal(exitStatus, 2);
  const envelope = JSON.parse(stdoutText);
  assert.equal(envelope.ok, false);
  assert.equal(envelope.error.code, "INVALID_ARGS");
  assert.equal(envelope.error.retryable, false);
  assert.equal(envelope.error.tool, "upload_file");
  assert.match(envelope.error.message, /Invalid arguments for "upload_file":/);
  assert.match(envelope.error.message, /Missing required argument "--remotePath"/);
  assert.match(envelope.error.message, /Invalid value for "--retryPolicy"/);
  assert.match(envelope.error.hint, /ods schema upload_file/);
  assert.match(
    stderrText,
    /^Error \[INVALID_ARGS\]: Invalid arguments for "upload_file":/,
  );
  assert.match(stderrText, /Missing required argument "--remotePath"/);
  assert.match(stderrText, /Invalid value for "--retryPolicy"/);
});

// --- B1 regression: preserve raw string flag text for string schema properties ---

async function invokeCliWithTool(tool: typeof uploadFile, argv: string[]) {
  let bootstrapCalls = 0;
  let receivedArgs: Record<string, unknown> | undefined;
  const stdout = makeStream();
  const stderr = makeStream();

  const exitCode = await runCli([tool.name, ...argv], {
    getToolRegistry: () => ({
      profile: "full",
      disabledTools: [],
      tools: [tool],
      handlers: {
        [tool.name]: async (args) => {
          receivedArgs = args;
          return { content: [{ type: "text", text: '{"ok":true}' }] };
        },
      },
    }),
    bootstrap: async () => {
      bootstrapCalls++;
    },
    stdout: stdout.stream,
    stderr: stderr.stream,
  });

  return {
    exitCode,
    bootstrapCalls,
    receivedArgs,
    stdout: stdout.read(),
    stderr: stderr.read(),
  };
}

test("CLI preserves numeric and literal strings on explicit string flags", async () => {
  const getByItemId = await invokeCliWithTool(getListItem, [
    "--listId=orders",
    "--itemId=42",
  ]);
  assert.equal(getByItemId.exitCode, 0);
  assert.deepEqual(getByItemId.receivedArgs, {
    listId: "orders",
    itemId: "42",
  });

  const getByAliasId = await invokeCliWithTool(getListItem, [
    "--listId",
    "orders",
    "--id",
    "42",
  ]);
  assert.equal(getByAliasId.exitCode, 0);
  assert.deepEqual(getByAliasId.receivedArgs, {
    listId: "orders",
    itemId: "42",
  });

  const updateRes = await invokeCliWithTool(updateListItem, [
    "--listId=orders",
    "--id=42",
    "--json",
    '{"fields":{"Title":"Updated"}}',
  ]);
  assert.equal(updateRes.exitCode, 0);
  assert.deepEqual(updateRes.receivedArgs, {
    listId: "orders",
    itemId: "42",
    fields: { Title: "Updated" },
  });

  const deleteRes = await invokeCliWithTool(deleteListItem, [
    "--listId=orders",
    "--itemId=42",
  ]);
  assert.equal(deleteRes.exitCode, 0);
  assert.deepEqual(deleteRes.receivedArgs, {
    listId: "orders",
    itemId: "42",
  });

  const versionRes = await invokeCliWithTool(versionManagement, [
    "--path=/Docs/a.docx",
    "--action=restore",
    "--versionId=1.0",
  ]);
  assert.equal(versionRes.exitCode, 0);
  assert.deepEqual(versionRes.receivedArgs, {
    itemPath: "/Docs/a.docx",
    action: "restore",
    versionId: "1.0",
  });

  const folderZero = await invokeCliWithTool(createFolder, [
    "--name=01",
    "--path=2026",
  ]);
  assert.equal(folderZero.exitCode, 0);
  assert.deepEqual(folderZero.receivedArgs, {
    name: "01",
    parentPath: "2026",
  });

  const folderLiterals = await invokeCliWithTool(createFolder, [
    "--name=true",
    "--path=null",
  ]);
  assert.equal(folderLiterals.exitCode, 0);
  assert.deepEqual(folderLiterals.receivedArgs, {
    name: "true",
    parentPath: "null",
  });

  const searchNumeric = await invokeCliWithTool(searchFiles, ["--query=2026"]);
  assert.equal(searchNumeric.exitCode, 0);
  assert.deepEqual(searchNumeric.receivedArgs, { query: "2026" });

  const listNumericPath = await invokeCliWithTool(listFiles, [
    "--path=2026",
    "--limit=25",
  ]);
  assert.equal(listNumericPath.exitCode, 0);
  assert.deepEqual(listNumericPath.receivedArgs, { path: "2026", limit: 25 });
});

test("CLI avoids false conflict when --json string matches numeric CLI alias", async () => {
  const res = await invokeCliWithTool(getListItem, [
    "--listId=orders",
    "--json",
    '{"itemId":"42"}',
    "--id=42",
  ]);
  assert.equal(res.exitCode, 0);
  assert.equal(res.bootstrapCalls, 1);
  assert.deepEqual(res.receivedArgs, { listId: "orders", itemId: "42" });
});

test("CLI still fails closed on bare flags, wrong --json types, bad non-string coercions, and real conflicts", async () => {
  const barePath = await invokeCliWithTool(listFiles, ["--path"]);
  assert.equal(barePath.exitCode, 2);
  assert.equal(barePath.bootstrapCalls, 0);
  assert.match(barePath.stderr, /"--path": expected string, got boolean/);

  const explicitThenBare = await invokeCliWithTool(createFolder, [
    "--name=2026",
    "--name",
  ]);
  assert.equal(explicitThenBare.exitCode, 2);
  assert.equal(explicitThenBare.bootstrapCalls, 0);
  assert.match(
    explicitThenBare.stderr,
    /"--name": expected string, got boolean/,
  );

  const bareOverridesJson = await invokeCliWithTool(getListItem, [
    "--listId=orders",
    "--json",
    '{"itemId":"42"}',
    "--itemId",
  ]);
  assert.equal(bareOverridesJson.exitCode, 2);
  assert.equal(bareOverridesJson.bootstrapCalls, 0);
  assert.match(
    bareOverridesJson.stderr,
    /"--itemId": expected string, got boolean/,
  );

  const jsonWrongType = await invokeCliWithTool(getListItem, [
    "--listId=orders",
    "--json",
    '{"itemId":42}',
  ]);
  assert.equal(jsonWrongType.exitCode, 2);
  assert.equal(jsonWrongType.bootstrapCalls, 0);
  assert.match(jsonWrongType.stderr, /"--itemId": expected string, got number/);

  const jsonWrongTypeWithAlias = await invokeCliWithTool(getListItem, [
    "--listId=orders",
    "--json",
    '{"itemId":42}',
    "--id=42",
  ]);
  assert.equal(jsonWrongTypeWithAlias.exitCode, 2);
  assert.equal(jsonWrongTypeWithAlias.bootstrapCalls, 0);
  assert.match(
    jsonWrongTypeWithAlias.stderr,
    /Conflicting arguments for "--itemId"/,
  );

  const jsonSensitiveWrongType = await invokeCliWithTool(shareItem, [
    "--json",
    '{"itemId":"42","password":987654321}',
  ]);
  assert.equal(jsonSensitiveWrongType.exitCode, 2);
  assert.equal(jsonSensitiveWrongType.bootstrapCalls, 0);
  assert.doesNotMatch(jsonSensitiveWrongType.stderr, /987654321/);
  assert.match(jsonSensitiveWrongType.stderr, /\*\*\*/);

  const badNumber = await invokeCliWithTool(listFiles, ["--limit=ten"]);
  assert.equal(badNumber.exitCode, 2);
  assert.equal(badNumber.bootstrapCalls, 0);
  assert.match(badNumber.stderr, /"--limit": expected number, got string/);

  const badBoolean = await invokeCliWithTool(getFileMetadata, [
    "--id=42",
    "--includeVersions=yes",
  ]);
  assert.equal(badBoolean.exitCode, 2);
  assert.equal(badBoolean.bootstrapCalls, 0);
  assert.match(
    badBoolean.stderr,
    /"--includeVersions": expected boolean, got string/,
  );

  const rawFormatConflict = await invokeCliWithTool(uploadFile, [
    "--in=1.0",
    "--localPath=1",
    "--path=/Docs/a.txt",
  ]);
  assert.equal(rawFormatConflict.exitCode, 2);
  assert.equal(rawFormatConflict.bootstrapCalls, 0);
  assert.match(
    rawFormatConflict.stderr,
    /Conflicting arguments for "--localPath"/,
  );

  const twoAliasConflict = await invokeCliWithTool(uploadFile, [
    "--in=01",
    "--file=1",
    "--path=/Docs/a.txt",
  ]);
  assert.equal(twoAliasConflict.exitCode, 2);
  assert.equal(twoAliasConflict.bootstrapCalls, 0);
  assert.match(
    twoAliasConflict.stderr,
    /Conflicting arguments for "--localPath"/,
  );
});
