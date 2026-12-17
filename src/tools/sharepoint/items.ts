/**
 * SharePoint list item CRUD tools.
 */

import { Tool } from "@modelcontextprotocol/sdk/types.js";
import { getGraphClient } from "../../graph/client.js";
import { GraphResponse, ListItem } from "../../graph/models.js";
import {
  extractPaginatedResult,
  jsonTextResponse,
  toolErrorResponse,
} from "../../graph/contracts.js";
import { resolveRequiredSharePointSite } from "../../sharepoint/site-resolver.js";
import {
  type SharePointToolArgs,
  optionalNumber,
  optionalString,
  toSiteLookupInput,
} from "./shared.js";

// Tool 4: List items from a SharePoint list
export const listItems: Tool = {
  name: "list_items",
  description:
    "List items from a SharePoint list with filtering and pagination",
  inputSchema: {
    type: "object",
    properties: {
      siteId: {
        type: "string",
        description: "SharePoint site ID",
      },
      site: {
        type: "string",
        description: "Known SharePoint site alias or canonical URL",
      },
      siteUrl: {
        type: "string",
        description: "Canonical SharePoint site URL",
      },
      listId: {
        type: "string",
        description: "SharePoint list ID",
      },
      filter: {
        type: "string",
        description: "OData filter expression (e.g., \"Title eq 'Example'\")",
      },
      orderBy: {
        type: "string",
        description: 'Sort order (e.g., "Title", "Created desc")',
        default: "Created desc",
      },
      select: {
        type: "string",
        description:
          'Comma-separated list of fields to return (e.g., "Title,Author,Created")',
      },
      expand: {
        type: "string",
        description: "Comma-separated list of lookup fields to expand",
      },
      limit: {
        type: "number",
        description: "Maximum number of items to return",
        default: 100,
      },
      pageToken: {
        type: "string",
        description:
          "Opaque pagination token from a previous response (Graph nextLink)",
      },
    },
    required: ["listId"],
  },
};

export async function handleListItems(args: SharePointToolArgs) {
  try {
    const client = getGraphClient();
    const resolvedSite = await resolveRequiredSharePointSite(
      toSiteLookupInput(args),
      client,
    );
    const siteId = resolvedSite.siteId;
    const listId = optionalString(args.listId);
    const filter = optionalString(args.filter);
    const orderBy =
      typeof args.orderBy === "string" ? args.orderBy : "Created desc";
    const select = optionalString(args.select);
    const expand = optionalString(args.expand);
    const limit = optionalNumber(args.limit, 100);
    const pageToken = optionalString(args.pageToken);

    const endpoint = pageToken || `/sites/${siteId}/lists/${listId}/items`;
    const params: Record<string, string> = {
      $top: limit.toString(),
      $expand: "fields",
      $orderby: orderBy,
    };

    if (filter) {
      params["$filter"] = filter;
    }

    if (select) {
      params["$select"] =
        `id,webUrl,createdDateTime,lastModifiedDateTime,createdBy,lastModifiedBy,contentType,fields(${select})`;
    }

    if (expand) {
      params["$expand"] += `,fields(${expand})`;
    }

    const response = await client.get<GraphResponse<ListItem>>(
      endpoint,
      pageToken ? undefined : params,
    );

    if (response.success && response.data) {
      const { items, pagination } = extractPaginatedResult(
        response.data,
        limit,
        endpoint,
      );

      return jsonTextResponse({
        siteId,
        site: resolvedSite,
        listId,
        filter: filter || "none",
        orderBy,
        itemCount: items.length,
        pagination,
        items: items.map((item: ListItem) => ({
          id: item.id,
          webUrl: item.webUrl,
          createdDateTime: item.createdDateTime,
          lastModifiedDateTime: item.lastModifiedDateTime,
          createdBy: item.createdBy?.user?.displayName,
          lastModifiedBy: item.lastModifiedBy?.user?.displayName,
          contentType: item.contentType?.name,
          fields: item.fields,
        })),
      });
    }

    throw new Error("Failed to retrieve list items");
  } catch (error) {
    return toolErrorResponse("list_items", error);
  }
}

// Tool 5: Get a specific list item
export const getListItem: Tool = {
  name: "get_list_item",
  description: "Get a specific item from a SharePoint list",
  inputSchema: {
    type: "object",
    properties: {
      siteId: {
        type: "string",
        description: "SharePoint site ID",
      },
      site: {
        type: "string",
        description: "Known SharePoint site alias or canonical URL",
      },
      siteUrl: {
        type: "string",
        description: "Canonical SharePoint site URL",
      },
      listId: {
        type: "string",
        description: "SharePoint list ID",
      },
      itemId: {
        type: "string",
        description: "List item ID",
      },
      expand: {
        type: "string",
        description: "Comma-separated list of lookup fields to expand",
      },
    },
    required: ["listId", "itemId"],
  },
};

export async function handleGetListItem(args: SharePointToolArgs) {
  try {
    const client = getGraphClient();
    const resolvedSite = await resolveRequiredSharePointSite(
      toSiteLookupInput(args),
      client,
    );
    const siteId = resolvedSite.siteId;
    const listId = optionalString(args.listId);
    const itemId = optionalString(args.itemId);
    const expand = optionalString(args.expand);

    const endpoint = `/sites/${siteId}/lists/${listId}/items/${itemId}`;
    const params: Record<string, string> = {
      $expand: "fields",
    };

    if (expand) {
      params["$expand"] += `,fields(${expand})`;
    }

    const response = await client.get<ListItem>(endpoint, params);

    if (response.success && response.data) {
      const item = response.data;

      return jsonTextResponse({
        siteId,
        site: resolvedSite,
        id: item.id,
        webUrl: item.webUrl,
        createdDateTime: item.createdDateTime,
        lastModifiedDateTime: item.lastModifiedDateTime,
        createdBy: item.createdBy?.user?.displayName,
        lastModifiedBy: item.lastModifiedBy?.user?.displayName,
        contentType: item.contentType?.name,
        parentReference: item.parentReference,
        sharepointIds: item.sharepointIds,
        fields: item.fields,
      });
    }

    throw new Error("Failed to get list item");
  } catch (error) {
    return toolErrorResponse("get_list_item", error);
  }
}

// Tool 6: Create a new list item
export const createListItem: Tool = {
  name: "create_list_item",
  description: "Create a new item in a SharePoint list",
  inputSchema: {
    type: "object",
    properties: {
      siteId: {
        type: "string",
        description: "SharePoint site ID",
      },
      site: {
        type: "string",
        description: "Known SharePoint site alias or canonical URL",
      },
      siteUrl: {
        type: "string",
        description: "Canonical SharePoint site URL",
      },
      listId: {
        type: "string",
        description: "SharePoint list ID",
      },
      fields: {
        type: "object",
        description: "Field values for the new item (key-value pairs)",
        additionalProperties: true,
      },
      contentType: {
        type: "string",
        description: "Content type ID (optional)",
      },
    },
    required: ["listId", "fields"],
  },
};

export async function handleCreateListItem(args: SharePointToolArgs) {
  try {
    const client = getGraphClient();
    const resolvedSite = await resolveRequiredSharePointSite(
      toSiteLookupInput(args),
      client,
    );
    const siteId = resolvedSite.siteId;
    const listId = optionalString(args.listId);
    const fields = args.fields;
    const contentType = optionalString(args.contentType);

    const endpoint = `/sites/${siteId}/lists/${listId}/items`;
    const itemData: { fields: unknown; contentType?: { id: string } } = {
      fields,
    };

    if (contentType) {
      itemData.contentType = { id: contentType };
    }

    const response = await client.post<ListItem>(endpoint, itemData);

    if (response.success && response.data) {
      const item = response.data;

      return jsonTextResponse({
        success: true,
        message: "List item created successfully",
        siteId,
        site: resolvedSite,
        item: {
          id: item.id,
          webUrl: item.webUrl,
          createdDateTime: item.createdDateTime,
          contentType: item.contentType?.name,
          fields: item.fields,
        },
      });
    }

    throw new Error("Failed to create list item");
  } catch (error) {
    return toolErrorResponse("create_list_item", error);
  }
}

// Tool 7: Update a list item
export const updateListItem: Tool = {
  name: "update_list_item",
  description: "Update an existing item in a SharePoint list",
  inputSchema: {
    type: "object",
    properties: {
      siteId: {
        type: "string",
        description: "SharePoint site ID",
      },
      site: {
        type: "string",
        description: "Known SharePoint site alias or canonical URL",
      },
      siteUrl: {
        type: "string",
        description: "Canonical SharePoint site URL",
      },
      listId: {
        type: "string",
        description: "SharePoint list ID",
      },
      itemId: {
        type: "string",
        description: "List item ID to update",
      },
      fields: {
        type: "object",
        description: "Field values to update (key-value pairs)",
        additionalProperties: true,
      },
    },
    required: ["listId", "itemId", "fields"],
  },
};

export async function handleUpdateListItem(args: SharePointToolArgs) {
  try {
    const client = getGraphClient();
    const resolvedSite = await resolveRequiredSharePointSite(
      toSiteLookupInput(args),
      client,
    );
    const siteId = resolvedSite.siteId;
    const listId = optionalString(args.listId);
    const itemId = optionalString(args.itemId);
    const fields = args.fields;

    const endpoint = `/sites/${siteId}/lists/${listId}/items/${itemId}/fields`;

    const response = await client.patch<Record<string, unknown>>(
      endpoint,
      fields,
    );

    if (response.success && response.data) {
      return jsonTextResponse({
        success: true,
        message: "List item updated successfully",
        siteId,
        site: resolvedSite,
        itemId,
        updatedFields: fields,
        result: response.data,
      });
    }

    throw new Error("Failed to update list item");
  } catch (error) {
    return toolErrorResponse("update_list_item", error);
  }
}

// Tool 8: Delete a list item
export const deleteListItem: Tool = {
  name: "delete_list_item",
  description: "Delete an item from a SharePoint list",
  inputSchema: {
    type: "object",
    properties: {
      siteId: {
        type: "string",
        description: "SharePoint site ID",
      },
      site: {
        type: "string",
        description: "Known SharePoint site alias or canonical URL",
      },
      siteUrl: {
        type: "string",
        description: "Canonical SharePoint site URL",
      },
      listId: {
        type: "string",
        description: "SharePoint list ID",
      },
      itemId: {
        type: "string",
        description: "List item ID to delete",
      },
    },
    required: ["listId", "itemId"],
  },
};

export async function handleDeleteListItem(args: SharePointToolArgs) {
  try {
    const client = getGraphClient();
    const resolvedSite = await resolveRequiredSharePointSite(
      toSiteLookupInput(args),
      client,
    );
    const siteId = resolvedSite.siteId;
    const listId = optionalString(args.listId);
    const itemId = optionalString(args.itemId);

    const endpoint = `/sites/${siteId}/lists/${listId}/items/${itemId}`;

    const response = await client.delete(endpoint);

    if (response.success) {
      return jsonTextResponse({
        success: true,
        message: "List item deleted successfully",
        itemId,
        siteId,
        site: resolvedSite,
        listId,
      });
    }

    throw new Error("Failed to delete list item");
  } catch (error) {
    return toolErrorResponse("delete_list_item", error);
  }
}
