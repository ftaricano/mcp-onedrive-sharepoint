import {
  mkdtempSync,
  mkdirSync,
  rmSync,
  writeFileSync,
  utimesSync,
} from "node:fs";
import { tmpdir } from "node:os";
import * as path from "node:path";
import { type GraphClient } from "../../graph/client.js";

export type ToolEnvelope = {
  content: Array<{ type: string; text: string }>;
  isError?: boolean;
};

type MockMethod =
  | "get"
  | "post"
  | "patch"
  | "delete"
  | "uploadFile"
  | "downloadFile";

type MockMethodFn = (...args: never[]) => unknown;
type MockHandlers = Partial<Record<MockMethod, MockMethodFn>>;

export function parsePayload<T = ReturnType<typeof JSON.parse>>(
  response: ToolEnvelope,
): T {
  return JSON.parse(response.content[0].text) as T;
}

export function createMockGraphClient(handlers: MockHandlers = {}) {
  const calls: Array<{ method: MockMethod; args: unknown[] }> = [];

  const makeMethod = (method: MockMethod) => {
    return async (...args: unknown[]) => {
      calls.push({ method, args });
      const handler = handlers[method];
      if (handler) {
        return await (handler as (...callArgs: unknown[]) => unknown)(...args);
      }

      return { success: true };
    };
  };

  return {
    calls,
    client: {
      get: makeMethod("get"),
      post: makeMethod("post"),
      patch: makeMethod("patch"),
      delete: makeMethod("delete"),
      uploadFile: makeMethod("uploadFile"),
      downloadFile: makeMethod("downloadFile"),
      cleanup: () => {},
    } as unknown as GraphClient,
    methodCalls(method: MockMethod) {
      return calls.filter((call) => call.method === method);
    },
  };
}

export function createTempDir(prefix: string): string {
  return mkdtempSync(path.join(tmpdir(), prefix));
}

export function cleanupTempDir(dirPath: string): void {
  rmSync(dirPath, { recursive: true, force: true });
}

export function writeFileWithMtime(
  filePath: string,
  contents: string | Buffer,
  mtime: Date,
): void {
  mkdirSync(path.dirname(filePath), { recursive: true });
  writeFileSync(filePath, contents);
  utimesSync(filePath, mtime, mtime);
}
