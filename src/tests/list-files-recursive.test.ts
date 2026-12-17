import test from "node:test";
import assert from "node:assert/strict";

import { __setGraphClientInstanceForTests } from "../graph/client.js";
import { type DriveItem, type GraphResponse } from "../graph/models.js";
import { handleListFiles, listFiles } from "../tools/files/index.js";
import { registerGraphClientTestLifecycle } from "./helpers/test-lifecycle.js";

type ToolEnvelope = {
  content: Array<{ type: string; text: string }>;
  isError?: boolean;
};

function parsePayload(response: ToolEnvelope) {
  return JSON.parse(response.content[0].text);
}

function makeFile(id: string, name: string, parentPath: string, parentId = "root-0"): DriveItem {
  return {
    id,
    name,
    size: 128,
    createdDateTime: "2026-01-01T00:00:00.000Z",
    lastModifiedDateTime: "2026-04-14T18:00:00.000Z",
    webUrl: `https://contoso.sharepoint.com/docs/${name}`,
    file: { mimeType: "text/plain" },
    parentReference: {
      driveId: "drive-acme",
      driveType: "documentLibrary",
      id: parentId,
      path: parentPath,
    },
    createdBy: { user: { id: "u1", displayName: "Acme User", userPrincipalName: "user@example.com" } },
    lastModifiedBy: { user: { id: "u1", displayName: "Acme User", userPrincipalName: "user@example.com" } },
  };
}

function makeFolder(
  id: string,
  name: string,
  parentPath: string,
  childCount = 1,
  parentId = "root-0",
): DriveItem {
  return {
    id,
    name,
    size: 0,
    createdDateTime: "2026-01-01T00:00:00.000Z",
    lastModifiedDateTime: "2026-04-14T18:00:00.000Z",
    webUrl: `https://contoso.sharepoint.com/docs/${name}`,
    folder: { childCount },
    parentReference: {
      driveId: "drive-acme",
      driveType: "documentLibrary",
      id: parentId,
      path: parentPath,
    },
    createdBy: { user: { id: "u1", displayName: "Acme User", userPrincipalName: "user@example.com" } },
    lastModifiedBy: { user: { id: "u1", displayName: "Acme User", userPrincipalName: "user@example.com" } },
  };
}

registerGraphClientTestLifecycle();

test("list_files schema exposes recursive, maxDepth, and maxItems with safe bounds", () => {
  const props = listFiles.inputSchema.properties as Record<string, Record<string, unknown>>;
  assert.equal(props.recursive.type, "boolean");
  assert.equal(props.recursive.default, false);
  assert.equal(props.maxDepth.type, "integer");
  assert.equal(props.maxDepth.default, 3);
  assert.equal(props.maxDepth.minimum, 1);
  assert.equal(props.maxDepth.maximum, 10);
  assert.equal(props.maxItems.type, "integer");
  assert.equal(props.maxItems.default, 200);
  assert.equal(props.maxItems.minimum, 1);
  assert.equal(props.maxItems.maximum, 1000);
});

test("list_files with recursive omitted or false remains 100% backwards compatible", async () => {
  const calls: string[] = [];
  __setGraphClientInstanceForTests({
    get: async (endpoint: string) => {
      calls.push(endpoint);
      return {
        success: true,
        data: {
          value: [
            makeFolder("dir-1", "Reports", "/drive/root:/Docs", 2),
            makeFile("file-1", "Summary.txt", "/drive/root:/Docs"),
          ],
        } as GraphResponse<DriveItem>,
      };
    },
    cleanup: () => {},
  } as unknown as ReturnType<typeof import("../graph/client.js").getGraphClient>);

  for (const args of [
    { driveId: "drive-acme", path: "/Docs" },
    { driveId: "drive-acme", path: "/Docs", recursive: false },
  ]) {
    calls.length = 0;
    const response = (await handleListFiles(args)) as ToolEnvelope;
    const payload = parsePayload(response);

    assert.equal(response.isError, undefined);
    assert.deepEqual(calls, ["/drives/drive-acme/root:/Docs:/children"]);
    assert.equal(payload.itemCount, 2);
    assert.equal("recursive" in payload, false);
    assert.equal("truncated" in payload, false);
    assert.equal("truncationReason" in payload, false);
    assert.equal("depth" in payload.items[0], false);
  }
});

test("list_files recursive traverses multi-level folders and signals maxDepth truncation", async () => {
  const tree: Record<string, DriveItem[]> = {
    "/drives/drive-acme/root:/Docs:/children": [
      makeFile("f-root", "root.txt", "/drive/root:/Docs", "root-0"),
      makeFolder("d-1", "Level1", "/drive/root:/Docs", 2, "root-0"),
      makeFolder("d-empty", "Empty", "/drive/root:/Docs", 0, "root-0"),
    ],
    "/drives/drive-acme/items/d-1/children": [
      makeFile("f-l1", "level1.txt", "/drive/root:/Docs/Level1", "d-1"),
      makeFolder("d-2", "Level2", "/drive/root:/Docs/Level1", 1, "d-1"),
    ],
    "/drives/drive-acme/items/d-2/children": [
      makeFile("f-l2", "level2.txt", "/drive/root:/Docs/Level1/Level2", "d-2"),
    ],
  };

  const calls: string[] = [];
  __setGraphClientInstanceForTests({
    get: async (endpoint: string) => {
      calls.push(endpoint);
      return { success: true, data: { value: tree[endpoint] ?? [] } };
    },
    cleanup: () => {},
  } as unknown as ReturnType<typeof import("../graph/client.js").getGraphClient>);

  // maxDepth=2 visits depth 1 and 2, sees folder d-2 at depth 2, and truncates with maxDepth
  const limited = parsePayload(
    (await handleListFiles({
      driveId: "drive-acme",
      path: "/Docs",
      recursive: true,
      maxDepth: 2,
    })) as ToolEnvelope,
  );
  assert.equal(limited.recursive, true);
  assert.equal(limited.maxDepth, 2);
  assert.equal(limited.truncated, true);
  assert.equal(limited.truncationReason, "maxDepth");
  assert.deepEqual(
    limited.items.map((i: { id: string; depth: number }) => [i.id, i.depth]),
    [
      ["f-root", 1],
      ["d-1", 1],
      ["d-empty", 1],
      ["f-l1", 2],
      ["d-2", 2],
    ],
  );
  assert.equal(calls.includes("/drives/drive-acme/items/d-empty/children"), false);
  assert.equal(calls.includes("/drives/drive-acme/items/d-2/children"), false);

  // maxDepth=3 reaches leaf level2.txt cleanly with truncated=false
  calls.length = 0;
  const full = parsePayload(
    (await handleListFiles({
      driveId: "drive-acme",
      path: "/Docs",
      recursive: true,
      maxDepth: 3,
    })) as ToolEnvelope,
  );
  assert.equal(full.truncated, false);
  assert.equal("truncationReason" in full, false);
  assert.equal(full.itemCount, 6);
  assert.equal(full.items[5].id, "f-l2");
  assert.equal(full.items[5].depth, 3);
});

test("list_files recursive enforces maxItems cap and stops extra Graph calls", async () => {
  const calls: string[] = [];
  const tree: Record<string, DriveItem[]> = {
    "/drives/drive-acme/root/children": [
      makeFile("f-1", "a.txt", "/drive/root:"),
      makeFolder("d-1", "Sub1", "/drive/root:", 5),
      makeFolder("d-2", "Sub2", "/drive/root:", 5),
    ],
    "/drives/drive-acme/items/d-1/children": [
      makeFile("f-2", "b.txt", "/drive/root:/Sub1", "d-1"),
      makeFile("f-3", "c.txt", "/drive/root:/Sub1", "d-1"),
    ],
    "/drives/drive-acme/items/d-2/children": [
      makeFile("f-4", "d.txt", "/drive/root:/Sub2", "d-2"),
    ],
  };

  __setGraphClientInstanceForTests({
    get: async (endpoint: string) => {
      calls.push(endpoint);
      return { success: true, data: { value: tree[endpoint] ?? [] } };
    },
    cleanup: () => {},
  } as unknown as ReturnType<typeof import("../graph/client.js").getGraphClient>);

  const payload = parsePayload(
    (await handleListFiles({
      driveId: "drive-acme",
      recursive: true,
      maxDepth: 3,
      maxItems: 4,
    })) as ToolEnvelope,
  );

  assert.equal(payload.itemCount, 4);
  assert.equal(payload.truncated, true);
  assert.equal(payload.truncationReason, "maxItems");
  assert.equal(payload.pagination.hasMore, true);
  assert.deepEqual(
    payload.items.map((i: { id: string }) => i.id),
    ["f-1", "d-1", "d-2", "f-2"],
  );
  assert.equal(calls.includes("/drives/drive-acme/items/d-2/children"), false);
});

test("list_files recursive prevents cycles by visited itemId (A -> B -> A and back to root)", async () => {
  const calls: string[] = [];
  const tree: Record<string, DriveItem[]> = {
    "/drives/drive-acme/root/children": [
      makeFolder("dir-a", "FolderA", "/drive/root:", 2, "root-id"),
    ],
    "/drives/drive-acme/items/dir-a/children": [
      makeFolder("dir-b", "FolderB", "/drive/root:/FolderA", 3, "dir-a"),
      makeFile("file-a", "a.txt", "/drive/root:/FolderA", "dir-a"),
    ],
    "/drives/drive-acme/items/dir-b/children": [
      makeFolder("dir-a", "CycleToA", "/drive/root:/FolderA/FolderB", 2, "dir-b"),
      makeFolder("dir-b", "SelfCycle", "/drive/root:/FolderA/FolderB", 2, "dir-b"),
      makeFolder("root-id", "CycleToRoot", "/drive/root:/FolderA/FolderB", 1, "dir-b"),
      makeFile("file-b", "b.txt", "/drive/root:/FolderA/FolderB", "dir-b"),
    ],
  };

  __setGraphClientInstanceForTests({
    get: async (endpoint: string) => {
      calls.push(endpoint);
      return { success: true, data: { value: tree[endpoint] ?? [] } };
    },
    cleanup: () => {},
  } as unknown as ReturnType<typeof import("../graph/client.js").getGraphClient>);

  const response = (await handleListFiles({
    driveId: "drive-acme",
    recursive: true,
    maxDepth: 10,
    maxItems: 100,
  })) as ToolEnvelope;
  const payload = parsePayload(response);

  assert.equal(response.isError, undefined);
  assert.equal(payload.truncated, false);
  assert.deepEqual(calls, [
    "/drives/drive-acme/root/children",
    "/drives/drive-acme/items/dir-a/children",
    "/drives/drive-acme/items/dir-b/children",
  ]);
  const ids = payload.items.map((i: { id: string }) => i.id);
  assert.ok(ids.includes("file-a"));
  assert.ok(ids.includes("file-b"));
  assert.equal(ids.filter((id: string) => id === "dir-a").length, 1);
  assert.equal(ids.filter((id: string) => id === "dir-b").length, 1);
});

test("list_files recursive follows safe Graph nextLink and rejects off-host nextLink", async () => {
  const nextPage =
    "https://graph.microsoft.com/v1.0/drives/drive-acme/root/children?$skiptoken=page2";
  __setGraphClientInstanceForTests({
    get: async (endpoint: string) => {
      if (endpoint === "/drives/drive-acme/root/children") {
        return {
          success: true,
          data: {
            value: [makeFile("f-1", "p1.txt", "/drive/root:")],
            "@odata.nextLink": nextPage,
          },
        };
      }
      if (endpoint === nextPage) {
        return {
          success: true,
          data: { value: [makeFile("f-2", "p2.txt", "/drive/root:")] },
        };
      }
      throw new Error(`Unexpected endpoint: ${endpoint}`);
    },
    cleanup: () => {},
  } as unknown as ReturnType<typeof import("../graph/client.js").getGraphClient>);

  const okPayload = parsePayload(
    (await handleListFiles({ driveId: "drive-acme", recursive: true })) as ToolEnvelope,
  );
  assert.equal(okPayload.itemCount, 2);
  assert.equal(okPayload.truncated, false);

  __setGraphClientInstanceForTests({
    get: async () => ({
      success: true,
      data: {
        value: [makeFile("f-1", "p1.txt", "/drive/root:")],
        "@odata.nextLink": "https://evil.example.com/v1.0/drives/drive-acme/root/children?$skiptoken=x",
      },
    }),
    cleanup: () => {},
  } as unknown as ReturnType<typeof import("../graph/client.js").getGraphClient>);

  const badRes = (await handleListFiles({ driveId: "drive-acme", recursive: true })) as ToolEnvelope;
  assert.equal(badRes.isError, true);
});

test("list_files recursive skips unsafe itemIds (including '.', '%', spaces) and atypical items without folder facet or remoteItem shortcuts", async () => {
  const calls: string[] = [];
  const remoteShortcut = {
    ...makeFolder("remote-1", "ExternalLink", "/drive/root:", 3),
    remoteItem: { id: "other-id", parentReference: { driveId: "other-drive" } },
  };
  const unsafeFolder = makeFolder("../escape", "Weird", "/drive/root:", 2);
  const dotFolder = makeFolder(".", "CurrentDir", "/drive/root:", 2);
  const percentFolder = makeFolder("dir%2Fencoded", "PercentId", "/drive/root:", 2);
  const spaceFolder = makeFolder("dir with spaces", "SpaceId", "/drive/root:", 2);
  const tabFolder = makeFolder("dir\twith-tab", "TabId", "/drive/root:", 2);
  const atypicalNoFacet: DriveItem = {
    ...makeFolder("atypical-1", "NoFacet", "/drive/root:", 2),
    folder: undefined,
    file: undefined,
  };
  const folderWithoutChildCount: DriveItem = {
    ...makeFolder("dir-no-count", "DynamicFolder", "/drive/root:", 1),
    folder: {} as DriveItem["folder"],
  };

  __setGraphClientInstanceForTests({
    get: async (endpoint: string) => {
      calls.push(endpoint);
      if (endpoint === "/drives/drive-acme/root/children") {
        return {
          success: true,
          data: {
            value: [
              remoteShortcut,
              unsafeFolder,
              dotFolder,
              percentFolder,
              spaceFolder,
              tabFolder,
              atypicalNoFacet,
              folderWithoutChildCount,
            ],
          },
        };
      }
      if (endpoint === "/drives/drive-acme/items/dir-no-count/children") {
        return {
          success: true,
          data: {
            value: [makeFile("f-inner", "inner.txt", "/drive/root:/DynamicFolder", "dir-no-count")],
          },
        };
      }
      throw new Error(`Unexpected endpoint: ${endpoint}`);
    },
    cleanup: () => {},
  } as unknown as ReturnType<typeof import("../graph/client.js").getGraphClient>);

  const payload = parsePayload(
    (await handleListFiles({ driveId: "drive-acme", recursive: true, maxDepth: 3 })) as ToolEnvelope,
  );
  assert.deepEqual(calls, [
    "/drives/drive-acme/root/children",
    "/drives/drive-acme/items/dir-no-count/children",
  ]);
  assert.equal(payload.itemCount, 9);
});

test("list_files fails closed on invalid maxDepth, maxItems, recursive, or recursive+pageToken before calling Graph", async () => {
  let graphCalls = 0;
  __setGraphClientInstanceForTests({
    get: async () => {
      graphCalls++;
      return { success: true, data: { value: [] } };
    },
    cleanup: () => {},
  } as unknown as ReturnType<typeof import("../graph/client.js").getGraphClient>);

  const invalidPayloads: Array<Record<string, unknown>> = [
    { recursive: true, maxDepth: 0 },
    { recursive: true, maxDepth: -1 },
    { recursive: true, maxDepth: 11 },
    { recursive: true, maxDepth: 2.5 },
    { recursive: true, maxDepth: Number.NaN },
    { recursive: true, maxDepth: Number.POSITIVE_INFINITY },
    { recursive: true, maxDepth: "3" },
    { recursive: true, maxItems: 0 },
    { recursive: true, maxItems: -5 },
    { recursive: true, maxItems: 1001 },
    { recursive: true, maxItems: 10.5 },
    { recursive: true, maxItems: Number.NaN },
    { recursive: false, maxDepth: 99 },
    { maxItems: -1 },
    { recursive: "true" },
    {
      recursive: true,
      pageToken: "https://graph.microsoft.com/v1.0/drives/drive-acme/root/children?$skiptoken=abc",
    },
  ];

  for (const args of invalidPayloads) {
    const res = (await handleListFiles(args)) as ToolEnvelope;
    assert.equal(res.isError, true, `expected error for ${JSON.stringify(args)}`);
    assert.match(res.content[0].text, /Error in list_files/);
  }
  assert.equal(graphCalls, 0, "no Graph calls may be executed on invalid parameters");
});
