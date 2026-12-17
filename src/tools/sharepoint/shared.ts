/**
 * Shared internal helpers and types for SharePoint tools.
 */

import { type SharePointSiteLookupInput } from "../../sharepoint/site-resolver.js";

export type SharePointToolArgs = Record<string, unknown>;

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

export function toSiteLookupInput(
  args: SharePointToolArgs,
): SharePointSiteLookupInput {
  return {
    site: optionalString(args.site),
    siteId: optionalString(args.siteId),
    siteUrl: optionalString(args.siteUrl),
  };
}
