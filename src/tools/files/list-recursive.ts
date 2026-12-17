import { type getGraphClient } from "../../graph/client.js";
import { extractPaginatedResult } from "../../graph/contracts.js";
import { GraphApiError } from "../../graph/error-handler.js";
import { type DriveItem, type GraphResponse } from "../../graph/models.js";
import {
  buildDriveChildrenEndpoint,
  buildDriveItemEndpoint,
  describeDriveTarget,
} from "../../graph/resource-resolver.js";

export const DEFAULT_RECURSIVE_MAX_DEPTH = 3;
export const MIN_RECURSIVE_MAX_DEPTH = 1;
export const MAX_RECURSIVE_MAX_DEPTH = 10;
export const DEFAULT_RECURSIVE_MAX_ITEMS = 200;
export const MIN_RECURSIVE_MAX_ITEMS = 1;
export const MAX_RECURSIVE_MAX_ITEMS = 1000;
export const MAX_RECURSIVE_PAGE_REQUESTS = 500;

export type RecursiveTruncationReason = "maxItems" | "maxDepth";

export interface RecursiveListOptions {
  recursive: boolean;
  maxDepth: number;
  maxItems: number;
}

export interface RecursiveListParams {
  path: string;
  siteId?: string;
  driveId?: string;
  resolvedSite?: unknown;
  filter?: string;
  orderBy: string;
  limit: number;
  maxDepth: number;
  maxItems: number;
}

type ExtendedDriveItem = DriveItem & { remoteItem?: unknown; package?: unknown };
const UNSAFE_ITEM_ID_RE = /[/?#\\\u0000-\u001f\u007f]|\.\./;

const validationError = (message: string): GraphApiError =>
  new GraphApiError({ error: { code: "InvalidRequest", message } }, "list_files", 400);

function parseBoundedInt(name: string, value: unknown, def: number, min: number, max: number): number {
  if (value === undefined) return def;
  if (typeof value !== "number" || !Number.isInteger(value) || value < min || value > max) {
    throw validationError(`Invalid "${name}": expected an integer between ${min} and ${max}.`);
  }
  return value;
}

export function parseRecursiveListOptions(args: Record<string, unknown>): RecursiveListOptions {
  if (args.recursive !== undefined && typeof args.recursive !== "boolean") {
    throw validationError('Invalid "recursive": expected a boolean.');
  }
  const recursive = args.recursive ?? false;
  const maxDepth = parseBoundedInt("maxDepth", args.maxDepth, DEFAULT_RECURSIVE_MAX_DEPTH, MIN_RECURSIVE_MAX_DEPTH, MAX_RECURSIVE_MAX_DEPTH);
  const maxItems = parseBoundedInt("maxItems", args.maxItems, DEFAULT_RECURSIVE_MAX_ITEMS, MIN_RECURSIVE_MAX_ITEMS, MAX_RECURSIVE_MAX_ITEMS);
  if (recursive && args.pageToken !== undefined && args.pageToken !== "") {
    throw validationError('"pageToken" cannot be combined with "recursive=true".');
  }
  return { recursive, maxDepth, maxItems };
}

const isSafeItemId = (id: unknown): id is string =>
  typeof id === "string" &&
  id.length > 0 &&
  id !== "." &&
  !UNSAFE_ITEM_ID_RE.test(id);

const isTraversableFolder = (item: ExtendedDriveItem): boolean =>
  Boolean(item.folder) &&
  !item.file &&
  !item.remoteItem &&
  !item.package &&
  !(typeof item.folder?.childCount === "number" && item.folder.childCount === 0);

const mapDriveItem = (item: DriveItem, depth: number) => ({
  id: item.id, name: item.name, size: item.size,
  type: item.file ? "file" : "folder", mimeType: item.file?.mimeType,
  lastModified: item.lastModifiedDateTime, webUrl: item.webUrl,
  path: item.parentReference?.path, driveId: item.parentReference?.driveId, depth,
});

export async function listFilesRecursively(
  client: ReturnType<typeof getGraphClient>,
  params: RecursiveListParams,
) {
  const { path, siteId, driveId, resolvedSite, filter, orderBy, limit, maxDepth, maxItems } = params;
  const pageLimit = typeof limit === "number" && Number.isInteger(limit) && limit > 0 ? Math.min(limit, maxItems) : maxItems;
  const queue: Array<{ endpoint: string; depth: number }> = [
    { endpoint: buildDriveChildrenEndpoint({ siteId, driveId, path }), depth: 1 },
  ];
  let queueIdx = 0;

  const visitedFolderIds = new Set<string>();
  const seenItemIds = new Set<string>();
  const visitedPageUrls = new Set<string>();
  const collected: Array<ReturnType<typeof mapDriveItem>> = [];

  let truncatedByItems = false;
  let truncatedByDepth = false;
  let requestCount = 0;

  while (queueIdx < queue.length) {
    if (collected.length >= maxItems) { truncatedByItems = true; break; }
    const current = queue[queueIdx++];
    let nextEndpoint: string | undefined = current.endpoint;
    let isFirstPage = true;

    while (nextEndpoint) {
      if (requestCount >= MAX_RECURSIVE_PAGE_REQUESTS) { truncatedByItems = true; break; }
      requestCount++;
      const currentEndpoint: string = nextEndpoint;
      const queryParams: Record<string, string> | undefined = isFirstPage
        ? { $orderby: orderBy, $top: String(Math.min(pageLimit, maxItems - collected.length)), ...(filter ? { $filter: filter } : {}) }
        : undefined;

      const response = await client.get<GraphResponse<DriveItem>>(currentEndpoint, queryParams);
      if (!response.success || !response.data) throw new Error("Failed to retrieve files");

      const { items, pagination } = extractPaginatedResult<DriveItem>(response.data, pageLimit, currentEndpoint);
      isFirstPage = false;

      if (current.depth === 1) {
        for (const item of items) {
          if (isSafeItemId(item.parentReference?.id)) visitedFolderIds.add(item.parentReference.id);
        }
      }

      for (const rawItem of items) {
        const item = rawItem as ExtendedDriveItem;
        if (isSafeItemId(item.id) && seenItemIds.has(item.id)) continue;
        if (collected.length >= maxItems) { truncatedByItems = true; break; }

        collected.push(mapDriveItem(item, current.depth));
        if (isSafeItemId(item.id)) seenItemIds.add(item.id);

        if (isTraversableFolder(item) && isSafeItemId(item.id) && !visitedFolderIds.has(item.id)) {
          if (current.depth < maxDepth) {
            visitedFolderIds.add(item.id);
            queue.push({
              endpoint: buildDriveItemEndpoint({ siteId, driveId, itemId: encodeURIComponent(item.id) }, "/children"),
              depth: current.depth + 1,
            });
          } else {
            truncatedByDepth = true;
          }
        }
      }

      if (truncatedByItems) break;
      if (pagination.nextPageToken) {
        if (collected.length >= maxItems) { truncatedByItems = true; break; }
        if (visitedPageUrls.has(pagination.nextPageToken)) break;
        visitedPageUrls.add(pagination.nextPageToken);
        nextEndpoint = pagination.nextPageToken;
      } else {
        nextEndpoint = undefined;
      }
    }
    if (truncatedByItems) break;
  }

  if (!truncatedByItems && collected.length >= maxItems && queueIdx < queue.length) truncatedByItems = true;

  const truncated = truncatedByItems || truncatedByDepth;
  const truncationReason: RecursiveTruncationReason | undefined = truncatedByItems ? "maxItems" : truncatedByDepth ? "maxDepth" : undefined;

  return {
    target: describeDriveTarget({ siteId, driveId }),
    site: resolvedSite,
    path: path || "/",
    recursive: true,
    maxDepth,
    maxItems,
    itemCount: collected.length,
    truncated,
    ...(truncationReason ? { truncationReason } : {}),
    pagination: { limit: maxItems, returned: collected.length, hasMore: truncated },
    items: collected,
  };
}
