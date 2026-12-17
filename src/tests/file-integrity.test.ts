import test from "node:test";
import assert from "node:assert/strict";
import { createHash } from "node:crypto";
import { execFile } from "node:child_process";
import { promisify } from "node:util";
import {
  mkdtempSync,
  mkdirSync,
  readFileSync,
  rmSync,
  writeFileSync,
} from "node:fs";
import { tmpdir } from "node:os";
import { join, resolve } from "node:path";
import {
  __setGraphClientInstanceForTests,
  type GraphClient,
} from "../graph/client.js";
import { metadataCache } from "../utils/cache-manager.js";
import {
  handleDownloadFile,
  handleUploadFile,
  uploadFile,
} from "../tools/files/index.js";
import {
  computeBufferSha256,
  hashLocalFileSha256,
  isSafeDriveItemId,
  parseUploadVerify,
  verifyUploadedItem,
  verifyWrittenFileIntegrity,
} from "../tools/files/integrity.js";
import { buildArgs, parseArgsDetailed } from "../cli/args.js";
import { validateToolArgs } from "../cli/validate.js";
import {
  createMockGraphClient,
  parsePayload,
} from "./helpers/tool-test-helpers.js";
import { registerGraphClientTestLifecycle } from "./helpers/test-lifecycle.js";

const execFileAsync = promisify(execFile);

registerGraphClientTestLifecycle();

function sha256Hex(data: Buffer | string): string {
  return createHash("sha256").update(data).digest("hex");
}

function createTempFixtureDir(t: test.TestContext): string {
  const dir = mkdtempSync(join(tmpdir(), "acme-integrity-"));
  const oldRoot = process.env.MCP_LOCAL_FILE_ROOT;
  process.env.MCP_LOCAL_FILE_ROOT = dir;
  t.after(() => {
    if (oldRoot === undefined) {
      delete process.env.MCP_LOCAL_FILE_ROOT;
    } else {
      process.env.MCP_LOCAL_FILE_ROOT = oldRoot;
    }
    rmSync(dir, { recursive: true, force: true });
  });
  return dir;
}

test("download_file returns sha256 and size without outputPath preserving v1 fields", async () => {
  const content = Buffer.from("quarterly acme report payload\n", "utf8");
  const expectedHash = sha256Hex(content);
  const item = {
    id: "item-dl-1",
    name: "report.txt",
    eTag: '"etag-1"',
    cTag: '"ctag-1"',
  };
  const mock = createMockGraphClient({
    get: async () => ({ success: true, data: item }),
    downloadFile: async () => ({ success: true, data: content }),
  });
  __setGraphClientInstanceForTests(mock.client as unknown as GraphClient);

  const response = await handleDownloadFile({
    fileId: item.id,
    driveId: "acme-drive",
  });
  assert.equal("isError" in response, false);
  const payload = parsePayload(response);

  assert.equal(payload.success, true);
  assert.equal(payload.target, "drive:acme-drive");
  assert.deepEqual(payload.file, item);
  assert.equal(payload.message, "File downloaded successfully");
  assert.equal(payload.size, content.length);
  assert.equal(payload.sha256, expectedHash);
  assert.match(payload.sha256, /^[0-9a-f]{64}$/);
  assert.equal(payload.contentType, "application/octet-stream");
  assert.equal(payload.data, `<${content.length} bytes of binary data>`);
});

test("download_file with outputPath writes file, verifies disk bytes, and returns sha256", async (t) => {
  const dir = createTempFixtureDir(t);
  const content = Buffer.from([0x00, 0x01, 0x7f, 0x80, 0xfe, 0xff, 0x42]);
  const expectedHash = sha256Hex(content);
  const outputPath = join(dir, "nested", "binary.bin");
  const item = {
    id: "item-dl-2",
    name: "binary.bin",
    eTag: '"etag-2"',
    cTag: '"ctag-2"',
  };
  const mock = createMockGraphClient({
    get: async () => ({ success: true, data: item }),
    downloadFile: async () => ({ success: true, data: content }),
  });
  __setGraphClientInstanceForTests(mock.client as unknown as GraphClient);

  const response = await handleDownloadFile({
    fileId: item.id,
    driveId: "acme-drive",
    outputPath,
  });
  assert.equal("isError" in response, false);
  const payload = parsePayload(response);

  assert.equal(payload.success, true);
  assert.equal(payload.target, "drive:acme-drive");
  assert.deepEqual(payload.file, item);
  assert.equal(payload.size, content.length);
  assert.equal(payload.sha256, expectedHash);
  assert.equal(payload.path, outputPath);
  assert.deepEqual(readFileSync(outputPath), content);
});

test("download_file handles empty 0-byte file with standard empty SHA-256", async (t) => {
  const dir = createTempFixtureDir(t);
  const outputPath = join(dir, "empty.txt");
  const emptyHash =
    "e3b0c44298fc1c149afbf4c8996fb92427ae41e4649b934ca495991b7852b855";
  const mock = createMockGraphClient({
    get: async () => ({
      success: true,
      data: { id: "item-empty", name: "empty.txt" },
    }),
    downloadFile: async () => ({ success: true, data: Buffer.alloc(0) }),
  });
  __setGraphClientInstanceForTests(mock.client as unknown as GraphClient);

  const response = await handleDownloadFile({
    fileId: "item-empty",
    outputPath,
  });
  const payload = parsePayload(response);

  assert.equal(payload.success, true);
  assert.equal(payload.size, 0);
  assert.equal(payload.sha256, emptyHash);
  assert.equal(readFileSync(outputPath).length, 0);
});

test("verifyWrittenFileIntegrity fails closed on disk size or sha256 mismatch without leaking path", async (t) => {
  const dir = createTempFixtureDir(t);
  const target = join(dir, "disk-check.bin");
  const original = Buffer.from("abcd1234", "utf8");
  writeFileSync(target, original);

  const valid = await verifyWrittenFileIntegrity(
    target,
    computeBufferSha256(original),
    original.length,
  );
  assert.equal(valid.size, original.length);
  assert.equal(valid.sha256, sha256Hex(original));

  // Size mismatch
  await assert.rejects(
    verifyWrittenFileIntegrity(
      target,
      computeBufferSha256(original),
      original.length + 1,
    ),
    (err: unknown) => {
      assert.ok(err instanceof Error);
      assert.match(err.message, /size/i);
      assert.ok(!err.message.includes(dir));
      return true;
    },
  );

  // Same size, altered byte -> SHA-256 mismatch
  const corrupted = Buffer.from("abcd1235", "utf8");
  writeFileSync(target, corrupted);
  await assert.rejects(
    verifyWrittenFileIntegrity(
      target,
      computeBufferSha256(original),
      original.length,
    ),
    (err: unknown) => {
      assert.ok(err instanceof Error);
      assert.match(err.message, /sha256/i);
      assert.ok(!err.message.includes(dir));
      return true;
    },
  );
});

test("hashLocalFileSha256 streams multi-chunk regular files and rejects directories", async (t) => {
  const dir = createTempFixtureDir(t);
  const largeFile = join(dir, "multi-chunk.bin");
  const subdir = join(dir, "folder");
  mkdirSync(subdir);

  const content = Buffer.alloc(196 * 1024, 0x5a);
  content[0] = 0x11;
  content[content.length - 1] = 0x22;
  writeFileSync(largeFile, content);

  const result = await hashLocalFileSha256(largeFile);
  assert.equal(result.size, content.length);
  assert.equal(result.sha256, sha256Hex(content));

  await assert.rejects(hashLocalFileSha256(subdir), /regular file/i);
});

test("upload_file returns localSha256 and localSize without extra GET when verify is omitted or false", async (t) => {
  const dir = createTempFixtureDir(t);
  const localPath = join(dir, "upload.txt");
  const content = Buffer.from("acme upload body", "utf8");
  writeFileSync(localPath, content);

  const mock = createMockGraphClient({
    uploadFile: async () => ({
      success: true,
      data: {
        id: "item-up-1",
        name: "upload.txt",
        size: content.length,
        webUrl: "https://contoso.sharepoint.com/Docs/upload.txt",
        lastModifiedDateTime: "2026-12-17T12:00:00Z",
        eTag: '"etag-up-1"',
        cTag: '"ctag-up-1"',
      },
    }),
  });
  __setGraphClientInstanceForTests(mock.client as unknown as GraphClient);

  const response = await handleUploadFile({
    localPath,
    remotePath: "upload.txt",
    driveId: "acme-drive",
    retryPolicy: "single-attempt",
  });
  assert.equal("isError" in response, false);
  const payload = parsePayload(response);

  assert.equal(payload.success, true);
  assert.equal(payload.message, "File uploaded successfully");
  assert.equal(payload.target, "drive:acme-drive");
  assert.equal(payload.originalPath, "upload.txt");
  assert.equal(payload.finalPath, "upload.txt");
  assert.equal(payload.localSha256, sha256Hex(content));
  assert.equal(payload.localSize, content.length);
  assert.equal(payload.file.id, "item-up-1");
  assert.equal(payload.verification, undefined);
  assert.equal(mock.methodCalls("get").length, 0);
  assert.equal(mock.methodCalls("post").length, 0);
  assert.equal(mock.methodCalls("uploadFile").length, 1);
});

test("upload_file rejects invalid verify types fail-closed before any Graph call", async (t) => {
  const dir = createTempFixtureDir(t);
  const localPath = join(dir, "upload.txt");
  writeFileSync(localPath, "fixture");

  const mock = createMockGraphClient({
    uploadFile: async () => {
      throw new Error("should not be called");
    },
  });
  __setGraphClientInstanceForTests(mock.client as unknown as GraphClient);

  for (const invalid of ["true", "false", "", 1, 0, null, {}, []]) {
    assert.throws(() => parseUploadVerify(invalid), /verify/i);
    const response = await handleUploadFile({
      localPath,
      remotePath: "upload.txt",
      driveId: "acme-drive",
      verify: invalid,
    });
    assert.equal("isError" in response && response.isError, true);
  }
  assert.equal(mock.methodCalls("get").length, 0);
  assert.equal(mock.methodCalls("uploadFile").length, 0);
});

test("upload_file single-attempt rejects directories before any Graph request", async (t) => {
  const dir = createTempFixtureDir(t);
  const folder = join(dir, "not-a-file");
  mkdirSync(folder);

  const mock = createMockGraphClient({});
  __setGraphClientInstanceForTests(mock.client as unknown as GraphClient);

  const response = await handleUploadFile({
    localPath: folder,
    remotePath: "Docs/report.txt",
    driveId: "acme-drive",
    retryPolicy: "single-attempt",
  });
  assert.equal("isError" in response && response.isError, true);
  assert.equal(mock.calls.length, 0);
});

test("upload_file with verify=true performs read-after-write and matches size, eTag, cTag, and sha256Hash (case-insensitive)", async (t) => {
  const dir = createTempFixtureDir(t);
  const localPath = join(dir, "verified.txt");
  const content = Buffer.from("verified payload for contoso", "utf8");
  const expectedHash = sha256Hex(content);
  writeFileSync(localPath, content);

  const uploadedItem = {
    id: "item-ver-1",
    name: "verified.txt",
    size: content.length,
    webUrl: "https://contoso.sharepoint.com/Docs/verified.txt",
    lastModifiedDateTime: "2026-12-17T12:00:00Z",
    eTag: '"etag-ver-1"',
    cTag: '"ctag-ver-1"',
  };

  const mock = createMockGraphClient({
    uploadFile: async () => ({ success: true, data: uploadedItem }),
    get: async () => ({
      success: true,
      data: {
        id: uploadedItem.id,
        name: uploadedItem.name,
        size: content.length,
        eTag: uploadedItem.eTag,
        cTag: uploadedItem.cTag,
        file: {
          mimeType: "text/plain",
          hashes: {
            sha256Hash: expectedHash.toUpperCase(),
          },
        },
      },
    }),
  });
  __setGraphClientInstanceForTests(mock.client as unknown as GraphClient);

  const response = await handleUploadFile({
    localPath,
    remotePath: "Docs/verified.txt",
    driveId: "acme-drive",
    retryPolicy: "single-attempt",
    verify: true,
  });
  assert.equal("isError" in response, false);
  const payload = parsePayload(response);

  assert.equal(payload.success, true);
  assert.equal(payload.localSha256, expectedHash);
  assert.equal(payload.localSize, content.length);
  assert.deepEqual(payload.verification, {
    verified: true,
    method: "read-after-write",
    sizeMatch: true,
    eTagMatch: true,
    cTagMatch: true,
    remoteSha256Match: true,
    remote: {
      id: "item-ver-1",
      size: content.length,
      eTag: '"etag-ver-1"',
      cTag: '"ctag-ver-1"',
    },
  });

  const getCalls = mock.methodCalls("get");
  assert.equal(getCalls.length, 1);
  assert.deepEqual(getCalls[0].args, [
    "/drives/acme-drive/items/item-ver-1",
    { $select: "id,name,size,eTag,cTag,file" },
  ]);
});

test("upload_file with verify=true succeeds with null optional match flags when remote omits eTag, cTag, and sha256Hash", async (t) => {
  const dir = createTempFixtureDir(t);
  const localPath = join(dir, "minimal.txt");
  const content = Buffer.from("minimal remote metadata", "utf8");
  writeFileSync(localPath, content);

  const mock = createMockGraphClient({
    uploadFile: async () => ({
      success: true,
      data: { id: "item-min-1", name: "minimal.txt", size: content.length },
    }),
    get: async () => ({
      success: true,
      data: { id: "item-min-1", name: "minimal.txt", size: content.length },
    }),
  });
  __setGraphClientInstanceForTests(mock.client as unknown as GraphClient);

  const response = await handleUploadFile({
    localPath,
    remotePath: "minimal.txt",
    driveId: "acme-drive",
    retryPolicy: "single-attempt",
    verify: true,
  });
  const payload = parsePayload(response);

  assert.equal(payload.success, true);
  assert.deepEqual(payload.verification, {
    verified: true,
    method: "read-after-write",
    sizeMatch: true,
    eTagMatch: null,
    cTagMatch: null,
    remoteSha256Match: null,
    remote: {
      id: "item-min-1",
      size: content.length,
      eTag: null,
      cTag: null,
    },
  });
});

test("upload_file verify=true fails closed on size, upload-size, eTag, cTag, sha256Hash, id mismatch, and failed GET", async (t) => {
  const dir = createTempFixtureDir(t);
  const localPath = join(dir, "mismatch.txt");
  const content = Buffer.from("expected upload bytes", "utf8");
  const expectedHash = sha256Hex(content);
  writeFileSync(localPath, content);

  const baseUploadItem = {
    id: "item-bad-1",
    name: "mismatch.txt",
    size: content.length,
    eTag: '"etag-a"',
    cTag: '"ctag-a"',
  };

  const cases: Array<{
    name: string;
    uploadItem?: Record<string, unknown>;
    getImpl: () => Promise<unknown>;
    expectedPattern: RegExp;
    expectGetCalled?: boolean;
  }> = [
    {
      name: "remote size differs from localSize",
      getImpl: async () => ({
        success: true,
        data: { ...baseUploadItem, size: content.length + 5 },
      }),
      expectedPattern: /size/i,
    },
    {
      name: "remote size missing",
      getImpl: async () => ({
        success: true,
        data: { id: baseUploadItem.id, name: baseUploadItem.name },
      }),
      expectedPattern: /size/i,
    },
    {
      name: "upload response item.size differs from remote.size",
      uploadItem: { ...baseUploadItem, size: content.length + 10 },
      getImpl: async () => ({
        success: true,
        data: { ...baseUploadItem, size: content.length },
      }),
      expectedPattern: /size/i,
    },
    {
      name: "remote eTag differs",
      getImpl: async () => ({
        success: true,
        data: { ...baseUploadItem, eTag: '"etag-other"' },
      }),
      expectedPattern: /eTag/,
    },
    {
      name: "remote cTag differs",
      getImpl: async () => ({
        success: true,
        data: { ...baseUploadItem, cTag: '"ctag-other"' },
      }),
      expectedPattern: /cTag/,
    },
    {
      name: "remote sha256Hash differs",
      getImpl: async () => ({
        success: true,
        data: {
          ...baseUploadItem,
          file: {
            mimeType: "text/plain",
            hashes: { sha256Hash: "0".repeat(64) },
          },
        },
      }),
      expectedPattern: /sha256Hash/,
    },
    {
      name: "remote id missing (undefined)",
      getImpl: async () => ({
        success: true,
        data: {
          name: baseUploadItem.name,
          size: baseUploadItem.size,
          eTag: baseUploadItem.eTag,
          cTag: baseUploadItem.cTag,
        },
      }),
      expectedPattern: /\bid\b/i,
    },
    {
      name: "remote id non-string",
      getImpl: async () => ({
        success: true,
        data: { ...baseUploadItem, id: 12345 },
      }),
      expectedPattern: /\bid\b/i,
    },
    {
      name: "remote id differs",
      getImpl: async () => ({
        success: true,
        data: { ...baseUploadItem, id: "different-item-id" },
      }),
      expectedPattern: /\bid\b/i,
    },
    {
      name: "remote eTag missing when present on upload",
      getImpl: async () => ({
        success: true,
        data: {
          id: baseUploadItem.id,
          name: baseUploadItem.name,
          size: baseUploadItem.size,
          cTag: baseUploadItem.cTag,
        },
      }),
      expectedPattern: /eTag/,
    },
    {
      name: "remote eTag null when present on upload",
      getImpl: async () => ({
        success: true,
        data: { ...baseUploadItem, eTag: null },
      }),
      expectedPattern: /eTag/,
    },
    {
      name: "remote eTag empty string when present on upload",
      getImpl: async () => ({
        success: true,
        data: { ...baseUploadItem, eTag: "" },
      }),
      expectedPattern: /eTag/,
    },
    {
      name: "remote eTag non-string when present on upload",
      getImpl: async () => ({
        success: true,
        data: { ...baseUploadItem, eTag: 42 },
      }),
      expectedPattern: /eTag/,
    },
    {
      name: "remote eTag non-string even when absent on upload",
      uploadItem: {
        id: baseUploadItem.id,
        name: baseUploadItem.name,
        size: baseUploadItem.size,
      },
      getImpl: async () => ({
        success: true,
        data: {
          id: baseUploadItem.id,
          name: baseUploadItem.name,
          size: baseUploadItem.size,
          eTag: { bad: true },
        },
      }),
      expectedPattern: /eTag/,
    },
    {
      name: "remote cTag missing when present on upload",
      getImpl: async () => ({
        success: true,
        data: {
          id: baseUploadItem.id,
          name: baseUploadItem.name,
          size: baseUploadItem.size,
          eTag: baseUploadItem.eTag,
        },
      }),
      expectedPattern: /cTag/,
    },
    {
      name: "remote cTag null when present on upload",
      getImpl: async () => ({
        success: true,
        data: { ...baseUploadItem, cTag: null },
      }),
      expectedPattern: /cTag/,
    },
    {
      name: "remote cTag empty string when present on upload",
      getImpl: async () => ({
        success: true,
        data: { ...baseUploadItem, cTag: "" },
      }),
      expectedPattern: /cTag/,
    },
    {
      name: "remote cTag non-string when present on upload",
      getImpl: async () => ({
        success: true,
        data: { ...baseUploadItem, cTag: ["bad"] },
      }),
      expectedPattern: /cTag/,
    },
    {
      name: "remote cTag non-string even when absent on upload",
      uploadItem: {
        id: baseUploadItem.id,
        name: baseUploadItem.name,
        size: baseUploadItem.size,
      },
      getImpl: async () => ({
        success: true,
        data: {
          id: baseUploadItem.id,
          name: baseUploadItem.name,
          size: baseUploadItem.size,
          cTag: 99,
        },
      }),
      expectedPattern: /cTag/,
    },
    {
      name: "GET returns success=false",
      getImpl: async () => ({ success: false }),
      expectedPattern: /read-after-write|no item data/i,
    },
    {
      name: "GET throws with secret canary (redacted)",
      getImpl: async () => {
        throw new Error(
          "GET failed Authorization: Bearer secret-canary-token-xyz",
        );
      },
      expectedPattern: /Authorization: Bearer \*\*\*/,
    },
    {
      name: "missing item.id fails closed before GET",
      uploadItem: { ...baseUploadItem, id: "" },
      getImpl: async () => ({ success: true, data: baseUploadItem }),
      expectedPattern: /missing or unsafe/i,
      expectGetCalled: false,
    },
    {
      name: "dot item.id fails closed before GET",
      uploadItem: { ...baseUploadItem, id: "." },
      getImpl: async () => ({ success: true, data: baseUploadItem }),
      expectedPattern: /missing or unsafe/i,
      expectGetCalled: false,
    },
    {
      name: "unsafe traversal item.id fails closed before GET",
      uploadItem: { ...baseUploadItem, id: "../other-drive/item" },
      getImpl: async () => ({ success: true, data: baseUploadItem }),
      expectedPattern: /missing or unsafe/i,
      expectGetCalled: false,
    },
  ];

  for (const tc of cases) {
    const mock = createMockGraphClient({
      uploadFile: async () => ({
        success: true,
        data: tc.uploadItem ?? baseUploadItem,
      }),
      get: tc.getImpl,
    });
    __setGraphClientInstanceForTests(mock.client as unknown as GraphClient);

    const response = await handleUploadFile({
      localPath,
      remotePath: "mismatch.txt",
      driveId: "acme-drive",
      retryPolicy: "single-attempt",
      verify: true,
    });

    assert.equal(
      "isError" in response && response.isError,
      true,
      `Expected error for case: ${tc.name}`,
    );
    const serialized = JSON.stringify(response);
    assert.match(
      serialized,
      tc.expectedPattern,
      `Expected pattern for case: ${tc.name}`,
    );
    assert.ok(!serialized.includes("secret-canary-token-xyz"));
    assert.ok(!serialized.includes(dir));
    assert.equal(
      mock.methodCalls("get").length,
      tc.expectGetCalled === false ? 0 : 1,
      `Unexpected GET count for case: ${tc.name}`,
    );
  }

  // Also verify isSafeDriveItemId rejects unsafe characters and dot segments directly
  assert.equal(isSafeDriveItemId("01BYE5RZ6QN3ZWBTUFOFD3GSPGOHDJD36K"), true);
  assert.equal(isSafeDriveItemId("01BYE5RZ.123"), true);
  assert.equal(isSafeDriveItemId("."), false);
  assert.equal(isSafeDriveItemId(".."), false);
  assert.equal(isSafeDriveItemId("a/b"), false);
  assert.equal(isSafeDriveItemId("a?b=1"), false);
  assert.equal(isSafeDriveItemId("a#frag"), false);
  assert.equal(isSafeDriveItemId("a%2fb"), false);
  assert.equal(isSafeDriveItemId("a b"), false);
  assert.equal(expectedHash.length, 64);
});

test("upload_file with verify=true succeeds on large chunked upload (>= 4 MiB, default retryPolicy)", async (t) => {
  const dir = createTempFixtureDir(t);
  const localPath = join(dir, "large-chunked.bin");
  const largeSize = 4 * 1024 * 1024 + 1024;
  const content = Buffer.alloc(largeSize, 0x3c);
  content[0] = 0xaa;
  content[content.length - 1] = 0x55;
  const expectedHash = sha256Hex(content);
  writeFileSync(localPath, content);

  const uploadedItem = {
    id: "item-large-1",
    name: "large-chunked.bin",
    size: largeSize,
    webUrl: "https://contoso.sharepoint.com/Docs/large-chunked.bin",
    lastModifiedDateTime: "2026-12-17T12:00:00Z",
    eTag: '"etag-large-1"',
    cTag: '"ctag-large-1"',
  };

  let capturedUploadOptions: Record<string, unknown> | undefined;
  const mock = createMockGraphClient({
    uploadFile: async (
      _endpoint: string,
      _filePath: string,
      _fileName: string,
      options?: Record<string, unknown>,
    ) => {
      capturedUploadOptions = options;
      return { success: true, data: uploadedItem };
    },
    get: async (endpoint: string) => {
      if (endpoint === "/drives/acme-drive/items/item-large-1") {
        return {
          success: true,
          data: {
            ...uploadedItem,
            file: {
              mimeType: "application/octet-stream",
              hashes: { sha256Hash: expectedHash },
            },
          },
        };
      }
      return { success: true, data: { id: "folder-docs", folder: {} } };
    },
  });
  __setGraphClientInstanceForTests(mock.client as unknown as GraphClient);

  const response = await handleUploadFile({
    localPath,
    remotePath: "Docs/large-chunked.bin",
    driveId: "acme-drive",
    retryPolicy: "default",
    verify: true,
  });
  assert.equal("isError" in response, false);
  const payload = parsePayload(response);

  assert.equal(payload.success, true);
  assert.equal(payload.localSize, largeSize);
  assert.equal(payload.localSha256, expectedHash);
  assert.equal(capturedUploadOptions?.retryPolicy, "default");
  assert.deepEqual(payload.verification, {
    verified: true,
    method: "read-after-write",
    sizeMatch: true,
    eTagMatch: true,
    cTagMatch: true,
    remoteSha256Match: true,
    remote: {
      id: "item-large-1",
      size: largeSize,
      eTag: '"etag-large-1"',
      cTag: '"ctag-large-1"',
    },
  });
});

test("upload_file with verify=true succeeds for empty 0-byte file", async (t) => {
  const dir = createTempFixtureDir(t);
  const localPath = join(dir, "empty-upload.txt");
  const emptyHash =
    "e3b0c44298fc1c149afbf4c8996fb92427ae41e4649b934ca495991b7852b855";
  writeFileSync(localPath, Buffer.alloc(0));

  const uploadedItem = {
    id: "item-empty-up-1",
    name: "empty-upload.txt",
    size: 0,
    webUrl: "https://contoso.sharepoint.com/empty-upload.txt",
    lastModifiedDateTime: "2026-12-17T12:00:00Z",
    eTag: '"etag-empty-1"',
    cTag: '"ctag-empty-1"',
  };

  const mock = createMockGraphClient({
    uploadFile: async () => ({ success: true, data: uploadedItem }),
    get: async () => ({
      success: true,
      data: {
        ...uploadedItem,
        file: {
          mimeType: "text/plain",
          hashes: { sha256Hash: emptyHash },
        },
      },
    }),
  });
  __setGraphClientInstanceForTests(mock.client as unknown as GraphClient);

  const response = await handleUploadFile({
    localPath,
    remotePath: "empty-upload.txt",
    driveId: "acme-drive",
    retryPolicy: "single-attempt",
    verify: true,
  });
  assert.equal("isError" in response, false);
  const payload = parsePayload(response);

  assert.equal(payload.success, true);
  assert.equal(payload.localSize, 0);
  assert.equal(payload.localSha256, emptyHash);
  assert.deepEqual(payload.verification, {
    verified: true,
    method: "read-after-write",
    sizeMatch: true,
    eTagMatch: true,
    cTagMatch: true,
    remoteSha256Match: true,
    remote: {
      id: "item-empty-up-1",
      size: 0,
      eTag: '"etag-empty-1"',
      cTag: '"ctag-empty-1"',
    },
  });
});

test("verifyUploadedItem invalidates stale metadataCache entry before read-after-write GET", async () => {
  const endpoint = "/drives/acme-drive/items/item-cache-1";
  const cacheKey = `${endpoint}:${JSON.stringify({ $select: "id,name,size,eTag,cTag,file" })}`;
  metadataCache.set(cacheKey, {
    id: "item-cache-1",
    size: 999,
    eTag: '"stale-etag"',
  });
  assert.equal(metadataCache.has(cacheKey), true);

  let cacheWasClearedBeforeGet = false;
  const mock = createMockGraphClient({
    get: async () => {
      cacheWasClearedBeforeGet = !metadataCache.has(cacheKey);
      return {
        success: true,
        data: {
          id: "item-cache-1",
          name: "fresh.txt",
          size: 5,
          eTag: '"fresh-etag"',
          cTag: '"fresh-ctag"',
        },
      };
    },
  });

  const verification = await verifyUploadedItem(
    mock.client as unknown as GraphClient,
    {
      item: {
        id: "item-cache-1",
        name: "fresh.txt",
        size: 5,
        eTag: '"fresh-etag"',
        cTag: '"fresh-ctag"',
        createdDateTime: "2026-12-17T00:00:00Z",
        lastModifiedDateTime: "2026-12-17T00:00:00Z",
        webUrl: "https://contoso.sharepoint.com/fresh.txt",
        parentReference: {
          driveId: "acme-drive",
          driveType: "documentLibrary",
          id: "root",
          path: "/drive/root:",
        },
        createdBy: {
          user: {
            id: "u1",
            displayName: "Acme",
            userPrincipalName: "acme@example.com",
          },
        },
        lastModifiedBy: {
          user: {
            id: "u1",
            displayName: "Acme",
            userPrincipalName: "acme@example.com",
          },
        },
      },
      localSha256: sha256Hex("hello"),
      localSize: 5,
      driveId: "acme-drive",
    },
  );

  assert.equal(cacheWasClearedBeforeGet, true);
  assert.equal(verification.verified, true);
  assert.equal(verification.eTagMatch, true);
  assert.equal(verification.cTagMatch, true);
});

test("CLI schema validation supports --verify flag and rejects invalid verify values", async () => {
  assert.deepEqual(
    (uploadFile.inputSchema.properties as Record<string, unknown>).verify,
    {
      type: "boolean",
      description:
        "Perform read-after-write verification after upload (checks remote size, eTag, cTag, and sha256Hash when available)",
      default: false,
    },
  );

  const bare = parseArgsDetailed([
    "--localPath=./report.txt",
    "--remotePath=/Docs/report.txt",
    "--verify",
  ]);
  const bareResult = validateToolArgs(uploadFile, buildArgs(bare.parsed), {
    rawFlagValues: bare.rawFlagValues,
  });
  assert.equal(bareResult.valid, true);
  assert.equal(bareResult.args.verify, true);

  const explicitFalse = parseArgsDetailed([
    "--localPath=./report.txt",
    "--remotePath=/Docs/report.txt",
    "--verify=false",
  ]);
  const falseResult = validateToolArgs(
    uploadFile,
    buildArgs(explicitFalse.parsed),
    { rawFlagValues: explicitFalse.rawFlagValues },
  );
  assert.equal(falseResult.valid, true);
  assert.equal(falseResult.args.verify, false);

  for (const badFlag of ["--verify=yes", "--verify=1"]) {
    const parsed = parseArgsDetailed([
      "--localPath=./report.txt",
      "--remotePath=/Docs/report.txt",
      badFlag,
    ]);
    const validated = validateToolArgs(uploadFile, buildArgs(parsed.parsed), {
      rawFlagValues: parsed.rawFlagValues,
    });
    assert.equal(validated.valid, false);
    assert.match(validated.errors.join("\n"), /--verify.*boolean/i);
  }

  // Real CLI subprocess rejects invalid --verify before auth with exit code 2
  const cliPath = resolve("build/cli.js");
  let exitCode: number | undefined;
  let stdout = "";
  try {
    await execFileAsync(process.execPath, [
      cliPath,
      "upload_file",
      "--localPath=./report.txt",
      "--remotePath=/Docs/report.txt",
      "--verify=yes",
    ]);
  } catch (err: unknown) {
    const execErr = err as { code?: number; stdout?: string };
    exitCode = execErr.code;
    stdout = execErr.stdout ?? "";
  }
  assert.equal(exitCode, 2);
  const envelope = JSON.parse(stdout) as {
    ok: boolean;
    error: { code: string; message: string };
  };
  assert.equal(envelope.ok, false);
  assert.equal(envelope.error.code, "INVALID_ARGS");
  assert.match(envelope.error.message, /--verify/);
});
