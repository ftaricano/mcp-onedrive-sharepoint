/**
 * Shared internal helpers and types for OneDrive / SharePoint file tools.
 */

import { type getGraphClient } from "../../graph/client.js";
import { type DriveItem } from "../../graph/models.js";
import { resolveDriveTargetContext } from "../../sharepoint/site-resolver.js";

export type FileToolArgs = Record<string, unknown>;

export function optionalString(value: unknown): string | undefined {
  return typeof value === "string" ? value : undefined;
}

export function optionalBoolean(
  value: unknown,
  defaultValue: boolean,
): boolean {
  return typeof value === "boolean" ? value : defaultValue;
}

export function optionalNumber(value: unknown, defaultValue: number): number {
  return typeof value === "number" ? value : defaultValue;
}

export function optionalStringArray(value: unknown): string[] | undefined {
  if (!Array.isArray(value)) {
    return undefined;
  }
  return value.filter((item): item is string => typeof item === "string");
}

export async function resolveFileDriveContext(
  args: FileToolArgs,
  client: ReturnType<typeof getGraphClient>,
) {
  return resolveDriveTargetContext(
    {
      site: optionalString(args.site),
      siteId: optionalString(args.siteId),
      siteUrl: optionalString(args.siteUrl),
      driveId: optionalString(args.driveId),
    },
    client,
  );
}

export function mapDriveItemSummary(item: DriveItem) {
  return {
    id: item.id,
    name: item.name,
    size: item.size,
    type: item.file ? "file" : "folder",
    mimeType: item.file?.mimeType,
    lastModified: item.lastModifiedDateTime,
    webUrl: item.webUrl,
    path: item.parentReference.path,
    driveId: item.parentReference.driveId,
  };
}
