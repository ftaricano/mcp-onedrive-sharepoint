/**
 * SharePoint list discovery and schema inspection tools.
 */

import { Tool } from "@modelcontextprotocol/sdk/types.js";
import { getGraphClient } from "../../graph/client.js";
import {
  ContentType,
  GraphResponse,
  List,
  ListColumn,
} from "../../graph/models.js";
import {
  extractPaginatedResult,
  jsonTextResponse,
  toolErrorResponse,
} from "../../graph/contracts.js";
import { resolveRequiredSharePointSite } from "../../sharepoint/site-resolver.js";
import {
  type SharePointToolArgs,
  optionalBoolean,
  optionalNumber,
  optionalString,
  toSiteLookupInput,
} from "./shared.js";

// Tool 2: List SharePoint lists in a site
export const listSiteLists: Tool = {
  name: "list_site_lists",
  description: "List all SharePoint lists in a specific site",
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
      includeHidden: {
        type: "boolean",
        description: "Include hidden lists",
        default: false,
      },
      includeSystemLists: {
        type: "boolean",
        description: "Include system lists (like Workflow Tasks)",
        default: false,
      },
      limit: {
        type: "number",
        description: "Maximum number of lists to return",
        default: 100,
      },
      pageToken: {
        type: "string",
        description:
          "Opaque pagination token from a previous response (Graph nextLink)",
      },
    },
    required: [],
  },
};

export async function handleListSiteLists(args: SharePointToolArgs) {
  try {
    const client = getGraphClient();
    const resolvedSite = await resolveRequiredSharePointSite(
      toSiteLookupInput(args),
      client,
    );
    const siteId = resolvedSite.siteId;
    const includeHidden = optionalBoolean(args.includeHidden, false);
    const includeSystemLists = optionalBoolean(args.includeSystemLists, false);
    const limit = optionalNumber(args.limit, 100);
    const pageToken = optionalString(args.pageToken);

    const endpoint = pageToken || `/sites/${siteId}/lists`;
    const params: Record<string, string> = {
      $top: limit.toString(),
      $expand: "columns,contentTypes",
      $orderby: "displayName",
    };

    const response = await client.get<GraphResponse<List>>(
      endpoint,
      pageToken ? undefined : params,
    );

    if (response.success && response.data) {
      const { items: allLists, pagination } = extractPaginatedResult(
        response.data,
        limit,
        endpoint,
      );

      // Client-side filtering — Graph API /sites/{siteId}/lists has
      // limited $filter support so we filter after fetching.
      const lists = allLists.filter((list: List) => {
        if (!includeHidden && list.list?.hidden) return false;
        if (!includeSystemLists && list.displayName?.startsWith("_"))
          return false;
        return true;
      });

      return jsonTextResponse({
        siteId,
        site: resolvedSite,
        listCount: lists.length,
        includeHidden,
        includeSystemLists,
        pagination,
        lists: lists.map((list: List) => ({
          id: list.id,
          name: list.name,
          displayName: list.displayName,
          description: list.description,
          webUrl: list.webUrl,
          template: list.list?.template,
          hidden: list.list?.hidden,
          contentTypesEnabled: list.list?.contentTypesEnabled,
          columnCount: list.columns?.length || 0,
          contentTypeCount: list.contentTypes?.length || 0,
          createdDateTime: list.createdDateTime,
          lastModifiedDateTime: list.lastModifiedDateTime,
        })),
      });
    }

    throw new Error("Failed to retrieve lists");
  } catch (error) {
    return toolErrorResponse("list_site_lists", error);
  }
}

// Tool 3: Get list schema (columns and content types)
export const getListSchema: Tool = {
  name: "get_list_schema",
  description: "Get detailed schema information for a SharePoint list",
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
      includeContentTypes: {
        type: "boolean",
        description: "Include content type information",
        default: true,
      },
    },
    required: ["listId"],
  },
};

export async function handleGetListSchema(args: SharePointToolArgs) {
  try {
    const client = getGraphClient();
    const resolvedSite = await resolveRequiredSharePointSite(
      toSiteLookupInput(args),
      client,
    );
    const siteId = resolvedSite.siteId;
    const listId = optionalString(args.listId);
    const includeContentTypes = optionalBoolean(args.includeContentTypes, true);

    // Get list details with expanded information
    const listEndpoint = `/sites/${siteId}/lists/${listId}`;
    const expandItems = ["columns"];
    if (includeContentTypes) {
      expandItems.push("contentTypes");
    }

    const response = await client.get<List>(listEndpoint, {
      $expand: expandItems.join(","),
    });

    if (response.success && response.data) {
      const list = response.data;

      return jsonTextResponse({
        siteId,
        site: resolvedSite,
        list: {
          id: list.id,
          name: list.name,
          displayName: list.displayName,
          description: list.description,
          webUrl: list.webUrl,
          template: list.list?.template,
          hidden: list.list?.hidden,
          contentTypesEnabled: list.list?.contentTypesEnabled,
        },
        columns:
          list.columns?.map((column: ListColumn) => ({
            id: column.id,
            name: column.name,
            displayName: column.displayName,
            description: column.description,
            type: column.type,
            required: column.required,
            hidden: column.hidden,
            indexed: column.indexed,
            textSettings: column.text,
            numberSettings: column.number,
            choiceSettings: column.choice,
            lookupSettings: column.lookup,
          })) || [],
        contentTypes: includeContentTypes
          ? list.contentTypes?.map((ct: ContentType) => ({
              id: ct.id,
              name: ct.name,
              description: ct.description,
              group: ct.group,
              hidden: ct.hidden,
              readOnly: ct.readOnly,
              sealed: ct.sealed,
            })) || []
          : undefined,
      });
    }

    throw new Error("Failed to get list schema");
  } catch (error) {
    return toolErrorResponse("get_list_schema", error);
  }
}
