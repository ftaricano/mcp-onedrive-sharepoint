/**
 * SharePoint site discovery and alias/URL resolution tools.
 */

import { Tool } from "@modelcontextprotocol/sdk/types.js";
import { getGraphClient } from "../../graph/client.js";
import { GraphResponse, Site } from "../../graph/models.js";
import {
  extractPaginatedResult,
  jsonTextResponse,
  toolErrorResponse,
} from "../../graph/contracts.js";
import { SecurityValidator } from "../../utils/security-validator.js";
import {
  getKnownSharePointSites,
  resolveSharePointSiteReference,
} from "../../sharepoint/site-resolver.js";
import {
  type SharePointToolArgs,
  optionalBoolean,
  optionalNumber,
  optionalString,
  toSiteLookupInput,
} from "./shared.js";

// Tool 1: Discover SharePoint sites
export const discoverSites: Tool = {
  name: "discover_sites",
  description: "Discover SharePoint sites accessible by the user",
  inputSchema: {
    type: "object",
    properties: {
      search: {
        type: "string",
        description: "Search term to filter sites by name or description",
      },
      limit: {
        type: "number",
        description: "Maximum number of sites to return",
        default: 50,
      },
      includePersonalSite: {
        type: "boolean",
        description:
          "Also include the tenant root SharePoint site (`/sites/root`) when available",
        default: false,
      },
      pageToken: {
        type: "string",
        description:
          "Opaque pagination token from a previous response (Graph nextLink)",
      },
    },
  },
};

function buildDiscoverSitesEndpoint(search?: string): {
  endpoint: string;
  searchLabel: string;
} {
  if (!search) {
    return {
      endpoint: "/sites?search=*",
      searchLabel: "all sites",
    };
  }

  const validation = SecurityValidator.validateSearchQuery(search);
  if (!validation.isValid || !validation.sanitized) {
    throw new Error(validation.error || "Invalid search query");
  }

  return {
    endpoint: `/sites?search=${encodeURIComponent(validation.sanitized)}`,
    searchLabel: validation.sanitized,
  };
}

export async function handleDiscoverSites(args: SharePointToolArgs) {
  try {
    const client = getGraphClient();
    const search = optionalString(args.search);
    const limit = optionalNumber(args.limit, 50);
    const includePersonalSite = optionalBoolean(
      args.includePersonalSite,
      false,
    );
    const pageToken = optionalString(args.pageToken);

    let response;
    let searchLabel = "all sites";
    let requestEndpoint: string;

    if (pageToken) {
      requestEndpoint = pageToken;
      response = await client.get<GraphResponse<Site>>(pageToken);
    } else {
      const discoveryRequest = buildDiscoverSitesEndpoint(search);
      searchLabel = discoveryRequest.searchLabel;
      requestEndpoint = discoveryRequest.endpoint;
      response = await client.get<GraphResponse<Site>>(
        discoveryRequest.endpoint,
        {
          $top: limit.toString(),
        },
      );
    }

    if (!response.success || !response.data) {
      throw new Error("Failed to retrieve sites");
    }

    const { items, pagination } = extractPaginatedResult<Site>(
      response.data,
      limit,
      requestEndpoint,
    );
    const sites: Site[] = [...items];

    if (includePersonalSite && !pageToken) {
      try {
        const personalSiteResponse = await client.get<Site>("/sites/root");
        if (personalSiteResponse.success && personalSiteResponse.data) {
          const alreadyIncluded = sites.some(
            (site) => site.id === personalSiteResponse.data?.id,
          );
          if (!alreadyIncluded) {
            sites.unshift(personalSiteResponse.data);
          }
        }
      } catch {
        // Personal site access may not be available, continue without it
      }
    }

    return jsonTextResponse({
      search: searchLabel,
      siteCount: sites.length,
      includePersonalSite,
      pagination: {
        ...pagination,
        returned: sites.length,
      },
      sites: sites.map((site: Site) => ({
        id: site.id,
        name: site.name || site.displayName,
        displayName: site.displayName,
        description: site.description,
        webUrl: site.webUrl,
        createdDateTime: site.createdDateTime,
        lastModifiedDateTime: site.lastModifiedDateTime,
        isRoot: !!site.root,
      })),
    });
  } catch (error) {
    return toolErrorResponse("discover_sites", error);
  }
}

export const resolveSite: Tool = {
  name: "resolve_site",
  description:
    "Resolve a SharePoint site from canonical aliases, siteId, or canonical URL without relying on discover_sites",
  inputSchema: {
    type: "object",
    properties: {
      site: {
        type: "string",
        description: "Known alias, site name hint, or canonical SharePoint URL",
      },
      siteId: {
        type: "string",
        description: "SharePoint site ID (passes through if already known)",
      },
      siteUrl: {
        type: "string",
        description: "Canonical SharePoint site URL",
      },
    },
  },
};

export async function handleResolveSite(args: SharePointToolArgs) {
  try {
    const client = getGraphClient();
    const resolved = await resolveSharePointSiteReference(
      toSiteLookupInput(args),
      client,
    );

    if (!resolved) {
      return jsonTextResponse({
        resolved: false,
        input: args,
        knownSites: getKnownSharePointSites().map((site) => ({
          key: site.key,
          name: site.name,
          siteId: site.siteId,
          siteUrl: site.siteUrl,
          driveId: site.driveId,
          aliases: site.aliases,
        })),
      });
    }

    return jsonTextResponse({
      resolved: true,
      site: resolved,
      knownSites: getKnownSharePointSites().map((site) => ({
        key: site.key,
        name: site.name,
        siteId: site.siteId,
        siteUrl: site.siteUrl,
        driveId: site.driveId,
        aliases: site.aliases,
      })),
    });
  } catch (error) {
    return toolErrorResponse("resolve_site", error);
  }
}
