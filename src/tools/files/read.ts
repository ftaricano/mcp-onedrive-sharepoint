/**
 * Read-only file discovery, search, and metadata tools for OneDrive and SharePoint.
 */

import { type Tool } from "@modelcontextprotocol/sdk/types.js";
import { getGraphClient } from "../../graph/client.js";
import {
  extractPaginatedResult,
  jsonTextResponse,
  toolErrorResponse,
} from "../../graph/contracts.js";
import { type DriveItem, type GraphResponse } from "../../graph/models.js";
import {
  buildDriveChildrenEndpoint,
  buildDriveItemEndpoint,
  buildDriveSearchEndpoint,
  describeDriveTarget,
} from "../../graph/resource-resolver.js";
import {
  DEFAULT_RECURSIVE_MAX_DEPTH,
  DEFAULT_RECURSIVE_MAX_ITEMS,
  MAX_RECURSIVE_MAX_DEPTH,
  MAX_RECURSIVE_MAX_ITEMS,
  MIN_RECURSIVE_MAX_DEPTH,
  MIN_RECURSIVE_MAX_ITEMS,
  listFilesRecursively,
  parseRecursiveListOptions,
} from "./list-recursive.js";
import {
  type FileToolArgs,
  mapDriveItemSummary,
  optionalBoolean,
  optionalNumber,
  optionalString,
  optionalStringArray,
  resolveFileDriveContext,
} from "./shared.js";

// Tool 1: List files and folders
export const listFiles: Tool = {
  name: "list_files",
  description: "List files and folders in OneDrive or SharePoint drive",
  inputSchema: {
    type: "object",
    properties: {
      path: {
        type: "string",
        description: 'Folder path (e.g., "/Documents" or "" for root)',
        default: "",
      },
      siteId: {
        type: "string",
        description:
          "SharePoint site ID (optional, if not provided uses personal OneDrive)",
      },
      site: {
        type: "string",
        description:
          'Known SharePoint site alias or canonical URL (e.g., "financeiro", "socios2")',
      },
      siteUrl: {
        type: "string",
        description:
          "Canonical SharePoint site URL (optional alternative to siteId)",
      },
      driveId: {
        type: "string",
        description:
          "Drive ID for a specific OneDrive or SharePoint document library",
      },
      filter: {
        type: "string",
        description: 'OData filter (e.g., "file ne null" for files only)',
      },
      orderBy: {
        type: "string",
        description: 'Sort order (e.g., "name", "lastModifiedDateTime desc")',
        default: "name",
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
      recursive: {
        type: "boolean",
        description:
          "Recursively traverse subfolders up to maxDepth and maxItems (default: false)",
        default: false,
      },
      maxDepth: {
        type: "integer",
        description: `Maximum folder recursion depth when recursive=true (integer ${MIN_RECURSIVE_MAX_DEPTH}..${MAX_RECURSIVE_MAX_DEPTH}, default: ${DEFAULT_RECURSIVE_MAX_DEPTH})`,
        default: DEFAULT_RECURSIVE_MAX_DEPTH,
        minimum: MIN_RECURSIVE_MAX_DEPTH,
        maximum: MAX_RECURSIVE_MAX_DEPTH,
      },
      maxItems: {
        type: "integer",
        description: `Maximum total items to return when recursive=true (integer ${MIN_RECURSIVE_MAX_ITEMS}..${MAX_RECURSIVE_MAX_ITEMS}, default: ${DEFAULT_RECURSIVE_MAX_ITEMS})`,
        default: DEFAULT_RECURSIVE_MAX_ITEMS,
        minimum: MIN_RECURSIVE_MAX_ITEMS,
        maximum: MAX_RECURSIVE_MAX_ITEMS,
      },
    },
  },
};

export async function handleListFiles(args: FileToolArgs = {}) {
  try {
    const recursiveOpts = parseRecursiveListOptions(args);
    const client = getGraphClient();
    const path = optionalString(args.path) ?? "";
    const filter = optionalString(args.filter);
    const orderBy = optionalString(args.orderBy) ?? "name";
    const limit = optionalNumber(args.limit, 100);
    const pageToken = optionalString(args.pageToken);

    const { siteId, driveId, resolvedSite } = await resolveFileDriveContext(
      args,
      client,
    );

    if (recursiveOpts.recursive) {
      const payload = await listFilesRecursively(client, {
        path,
        siteId,
        driveId,
        resolvedSite,
        filter,
        orderBy,
        limit,
        maxDepth: recursiveOpts.maxDepth,
        maxItems: recursiveOpts.maxItems,
      });
      return jsonTextResponse(payload);
    }

    const endpoint =
      pageToken || buildDriveChildrenEndpoint({ siteId, driveId, path });

    const params: Record<string, string> = {
      $orderby: orderBy,
      $top: limit.toString(),
    };

    if (filter) {
      params["$filter"] = filter;
    }

    const response = await client.get<GraphResponse<DriveItem>>(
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
        target: describeDriveTarget({ siteId, driveId }),
        site: resolvedSite,
        path: path || "/",
        itemCount: items.length,
        pagination,
        items: items.map(mapDriveItemSummary),
      });
    }

    throw new Error("Failed to retrieve files");
  } catch (error) {
    return toolErrorResponse("list_files", error);
  }
}

// Tool 7: Search files
export const searchFiles: Tool = {
  name: "search_files",
  description: "Search for files and folders in OneDrive or SharePoint",
  inputSchema: {
    type: "object",
    properties: {
      query: {
        type: "string",
        description: "Search query (file name, content, etc.)",
      },
      siteId: {
        type: "string",
        description: "SharePoint site ID (optional)",
      },
      site: {
        type: "string",
        description: "Known SharePoint site alias or canonical URL",
      },
      siteUrl: {
        type: "string",
        description:
          "Canonical SharePoint site URL (optional alternative to siteId)",
      },
      driveId: {
        type: "string",
        description: "Drive ID for a specific document library (optional)",
      },
      fileTypes: {
        type: "array",
        items: { type: "string" },
        description: 'Filter by file types (e.g., ["xlsx", "docx"])',
      },
      limit: {
        type: "number",
        description: "Maximum number of results",
        default: 50,
      },
      pageToken: {
        type: "string",
        description:
          "Opaque pagination token from a previous response (Graph nextLink)",
      },
    },
    required: ["query"],
  },
};

export async function handleSearchFiles(args: FileToolArgs = {}) {
  try {
    const client = getGraphClient();
    const query = optionalString(args.query) ?? "";
    const fileTypes = optionalStringArray(args.fileTypes);
    const limit = optionalNumber(args.limit, 50);
    const pageToken = optionalString(args.pageToken);
    const { siteId, driveId, resolvedSite } = await resolveFileDriveContext(
      args,
      client,
    );
    const endpoint =
      pageToken || buildDriveSearchEndpoint({ siteId, driveId }, query);

    const params: Record<string, string> = {
      $top: limit.toString(),
    };

    // Add file type filter if specified
    if (fileTypes && fileTypes.length > 0) {
      const typeFilter = fileTypes
        .map((type: string) => `endswith(name,'.${type}')`)
        .join(" or ");
      params["$filter"] = typeFilter;
    }

    const response = await client.get<GraphResponse<DriveItem>>(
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
        query,
        target: describeDriveTarget({ siteId, driveId }),
        site: resolvedSite,
        resultCount: items.length,
        pagination,
        results: items.map(mapDriveItemSummary),
      });
    }

    throw new Error("Search failed");
  } catch (error) {
    return toolErrorResponse("search_files", error);
  }
}

// Tool 8: Get file metadata
export const getFileMetadata: Tool = {
  name: "get_file_metadata",
  description: "Get detailed metadata for a file or folder",
  inputSchema: {
    type: "object",
    properties: {
      itemId: {
        type: "string",
        description: "Item ID",
      },
      itemPath: {
        type: "string",
        description: "Alternative: item path",
      },
      siteId: {
        type: "string",
        description: "SharePoint site ID (optional)",
      },
      site: {
        type: "string",
        description: "Known SharePoint site alias or canonical URL",
      },
      siteUrl: {
        type: "string",
        description:
          "Canonical SharePoint site URL (optional alternative to siteId)",
      },
      driveId: {
        type: "string",
        description: "Drive ID for a specific document library (optional)",
      },
      includeVersions: {
        type: "boolean",
        description: "Include version history",
        default: false,
      },
    },
    required: [],
  },
};

export async function handleGetFileMetadata(args: FileToolArgs = {}) {
  try {
    const client = getGraphClient();
    const itemId = optionalString(args.itemId);
    const itemPath = optionalString(args.itemPath);
    const includeVersions = optionalBoolean(args.includeVersions, false);
    const { siteId, driveId } = await resolveFileDriveContext(args, client);

    const endpoint = buildDriveItemEndpoint({
      itemId,
      itemPath,
      siteId,
      driveId,
    });

    const response = await client.get<DriveItem>(endpoint);

    if (response.success && response.data) {
      const item = response.data;

      const metadata: Record<string, unknown> = {
        id: item.id,
        name: item.name,
        size: item.size,
        type: item.file ? "file" : "folder",
        created: item.createdDateTime,
        lastModified: item.lastModifiedDateTime,
        webUrl: item.webUrl,
        downloadUrl: item["@microsoft.graph.downloadUrl"],
        path: item.parentReference.path,
        createdBy: item.createdBy.user.displayName,
        lastModifiedBy: item.lastModifiedBy.user.displayName,
      };

      if (item.file) {
        metadata.mimeType = item.file.mimeType;
        metadata.hashes = item.file.hashes;
      }

      if (item.folder) {
        metadata.childCount = item.folder.childCount;
      }

      if (includeVersions && item.file) {
        try {
          const versionsEndpoint = `${endpoint}/versions`;
          const versionsResponse = await client.get(versionsEndpoint);
          if (versionsResponse.success) {
            metadata.versions = versionsResponse.data;
          }
        } catch {
          metadata.versionsError = "Could not retrieve versions";
        }
      }

      return jsonTextResponse(metadata);
    }

    throw new Error("Failed to get metadata");
  } catch (error) {
    return toolErrorResponse("get_file_metadata", error);
  }
}
