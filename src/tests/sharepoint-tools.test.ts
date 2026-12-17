import test from "node:test";
import assert from "node:assert/strict";

import { __setGraphClientInstanceForTests } from "../graph/client.js";
import * as sharepointIndex from "../tools/sharepoint/index.js";
import { registerGraphClientTestLifecycle } from "./helpers/test-lifecycle.js";
import {
  createMockGraphClient,
  parsePayload,
  type ToolEnvelope,
} from "./helpers/tool-test-helpers.js";

registerGraphClientTestLifecycle();

test("src/tools/sharepoint/index.ts re-exports 100% of the v1 public API", () => {
  const expectedToolNames = [
    "discover_sites",
    "resolve_site",
    "list_site_lists",
    "get_list_schema",
    "list_items",
    "get_list_item",
    "create_list_item",
    "update_list_item",
    "delete_list_item",
  ];

  assert.deepEqual(
    sharepointIndex.sharepointTools.map((tool) => tool.name),
    expectedToolNames,
  );
  assert.deepEqual(
    Object.keys(sharepointIndex.sharepointHandlers),
    expectedToolNames,
  );

  assert.equal(
    sharepointIndex.sharepointHandlers.discover_sites,
    sharepointIndex.handleDiscoverSites,
  );
  assert.equal(
    sharepointIndex.sharepointHandlers.resolve_site,
    sharepointIndex.handleResolveSite,
  );
  assert.equal(
    sharepointIndex.sharepointHandlers.list_site_lists,
    sharepointIndex.handleListSiteLists,
  );
  assert.equal(
    sharepointIndex.sharepointHandlers.get_list_schema,
    sharepointIndex.handleGetListSchema,
  );
  assert.equal(
    sharepointIndex.sharepointHandlers.list_items,
    sharepointIndex.handleListItems,
  );
  assert.equal(
    sharepointIndex.sharepointHandlers.get_list_item,
    sharepointIndex.handleGetListItem,
  );
  assert.equal(
    sharepointIndex.sharepointHandlers.create_list_item,
    sharepointIndex.handleCreateListItem,
  );
  assert.equal(
    sharepointIndex.sharepointHandlers.update_list_item,
    sharepointIndex.handleUpdateListItem,
  );
  assert.equal(
    sharepointIndex.sharepointHandlers.delete_list_item,
    sharepointIndex.handleDeleteListItem,
  );

  assert.equal(sharepointIndex.discoverSites.name, "discover_sites");
  assert.equal(sharepointIndex.resolveSite.name, "resolve_site");
  assert.equal(sharepointIndex.listSiteLists.name, "list_site_lists");
  assert.equal(sharepointIndex.getListSchema.name, "get_list_schema");
  assert.equal(sharepointIndex.listItems.name, "list_items");
  assert.equal(sharepointIndex.getListItem.name, "get_list_item");
  assert.equal(sharepointIndex.createListItem.name, "create_list_item");
  assert.equal(sharepointIndex.updateListItem.name, "update_list_item");
  assert.equal(sharepointIndex.deleteListItem.name, "delete_list_item");
});

test("SharePoint list schema and list item CRUD handlers preserve endpoints and v1 JSON contracts", async () => {
  const mock = createMockGraphClient({
    get: async (endpoint: string) => {
      if (endpoint === "/sites/site-1/lists/list-1") {
        return {
          success: true,
          data: {
            id: "list-1",
            name: "Projects",
            displayName: "Projects",
            description: "Project tracker",
            webUrl: "https://contoso.sharepoint.com/sites/acme/Lists/Projects",
            list: {
              template: "genericList",
              hidden: false,
              contentTypesEnabled: true,
            },
            columns: [
              {
                id: "col-1",
                name: "Title",
                displayName: "Title",
                type: "text",
                required: true,
                hidden: false,
                indexed: true,
              },
            ],
            contentTypes: [
              {
                id: "ct-1",
                name: "Item",
                group: "List Content Types",
                hidden: false,
                readOnly: false,
                sealed: false,
              },
            ],
          },
        };
      }
      if (endpoint === "/sites/site-1/lists/list-1/items/item-7") {
        return {
          success: true,
          data: {
            id: "item-7",
            webUrl:
              "https://contoso.sharepoint.com/sites/acme/Lists/Projects/7",
            createdDateTime: "2026-04-01T00:00:00.000Z",
            lastModifiedDateTime: "2026-04-02T00:00:00.000Z",
            createdBy: { user: { displayName: "Acme User" } },
            lastModifiedBy: { user: { displayName: "Acme User" } },
            contentType: { id: "ct-1", name: "Item" },
            parentReference: { id: "list-1", siteId: "site-1" },
            sharepointIds: {
              listId: "list-1",
              listItemId: "7",
              listItemUniqueId: "uid-7",
            },
            fields: { Title: "Alpha" },
          },
        };
      }
      throw new Error(`Unexpected GET ${endpoint}`);
    },
    post: async (endpoint: string, body: unknown) => {
      assert.equal(endpoint, "/sites/site-1/lists/list-1/items");
      assert.deepEqual(body, {
        fields: { Title: "Beta" },
        contentType: { id: "ct-1" },
      });
      return {
        success: true,
        data: {
          id: "item-8",
          webUrl: "https://contoso.sharepoint.com/sites/acme/Lists/Projects/8",
          createdDateTime: "2026-04-03T00:00:00.000Z",
          contentType: { id: "ct-1", name: "Item" },
          fields: { Title: "Beta" },
        },
      };
    },
    patch: async (endpoint: string, body: unknown) => {
      assert.equal(endpoint, "/sites/site-1/lists/list-1/items/item-8/fields");
      assert.deepEqual(body, { Title: "Beta Updated" });
      return {
        success: true,
        data: { Title: "Beta Updated" },
      };
    },
    delete: async (endpoint: string) => {
      assert.equal(endpoint, "/sites/site-1/lists/list-1/items/item-8");
      return { success: true };
    },
  });

  __setGraphClientInstanceForTests(mock.client);

  const schemaRes = (await sharepointIndex.handleGetListSchema({
    siteId: "site-1",
    listId: "list-1",
    includeContentTypes: true,
  })) as ToolEnvelope;
  assert.equal(schemaRes.isError, undefined);
  const schemaPayload = parsePayload(schemaRes);
  assert.equal(schemaPayload.list.id, "list-1");
  assert.equal(schemaPayload.columns.length, 1);
  assert.equal(schemaPayload.contentTypes.length, 1);
  assert.deepEqual(mock.methodCalls("get")[0].args, [
    "/sites/site-1/lists/list-1",
    { $expand: "columns,contentTypes" },
  ]);

  const getItemRes = (await sharepointIndex.handleGetListItem({
    siteId: "site-1",
    listId: "list-1",
    itemId: "item-7",
    expand: "Author",
  })) as ToolEnvelope;
  assert.equal(getItemRes.isError, undefined);
  const getItemPayload = parsePayload(getItemRes);
  assert.equal(getItemPayload.id, "item-7");
  assert.equal(getItemPayload.fields.Title, "Alpha");
  assert.deepEqual(mock.methodCalls("get")[1].args, [
    "/sites/site-1/lists/list-1/items/item-7",
    { $expand: "fields,fields(Author)" },
  ]);

  const createRes = (await sharepointIndex.handleCreateListItem({
    siteId: "site-1",
    listId: "list-1",
    fields: { Title: "Beta" },
    contentType: "ct-1",
  })) as ToolEnvelope;
  assert.equal(createRes.isError, undefined);
  const createPayload = parsePayload(createRes);
  assert.equal(createPayload.success, true);
  assert.equal(createPayload.item.id, "item-8");

  const updateRes = (await sharepointIndex.handleUpdateListItem({
    siteId: "site-1",
    listId: "list-1",
    itemId: "item-8",
    fields: { Title: "Beta Updated" },
  })) as ToolEnvelope;
  assert.equal(updateRes.isError, undefined);
  const updatePayload = parsePayload(updateRes);
  assert.equal(updatePayload.success, true);
  assert.equal(updatePayload.result.Title, "Beta Updated");

  const deleteRes = (await sharepointIndex.handleDeleteListItem({
    siteId: "site-1",
    listId: "list-1",
    itemId: "item-8",
  })) as ToolEnvelope;
  assert.equal(deleteRes.isError, undefined);
  const deletePayload = parsePayload(deleteRes);
  assert.equal(deletePayload.success, true);
  assert.equal(deletePayload.itemId, "item-8");
});
