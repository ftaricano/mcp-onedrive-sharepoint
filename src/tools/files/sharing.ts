/**
 * File and folder sharing link tools for OneDrive and SharePoint.
 */

import { type Tool } from "@modelcontextprotocol/sdk/types.js";
import { getGraphClient } from "../../graph/client.js";
import { jsonTextResponse, toolErrorResponse } from "../../graph/contracts.js";
import { type Permission } from "../../graph/models.js";
import { buildDriveItemEndpoint } from "../../graph/resource-resolver.js";
import {
  type FileToolArgs,
  optionalString,
  resolveFileDriveContext,
} from "./shared.js";

// Tool 9: Share file/folder
export const shareItem: Tool = {
  name: "share_item",
  description: "Create a sharing link for a file or folder",
  inputSchema: {
    type: "object",
    properties: {
      itemId: {
        type: "string",
        description: "Item ID to share",
      },
      itemPath: {
        type: "string",
        description: "Alternative: item path to share",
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
      type: {
        type: "string",
        enum: ["view", "edit", "embed"],
        description: "Type of sharing link",
        default: "view",
      },
      scope: {
        type: "string",
        enum: ["anonymous", "organization", "users"],
        description: "Who can access the link",
        default: "organization",
      },
      expirationDateTime: {
        type: "string",
        description: "Link expiration (ISO 8601 format, optional)",
      },
      password: {
        type: "string",
        description: "Password protection (optional)",
      },
    },
    required: [],
  },
};

export async function handleShareItem(args: FileToolArgs = {}) {
  try {
    const client = getGraphClient();
    const itemId = optionalString(args.itemId);
    const itemPath = optionalString(args.itemPath);
    const type = optionalString(args.type) ?? "view";
    const scope = optionalString(args.scope) ?? "organization";
    const expirationDateTime = optionalString(args.expirationDateTime);
    const password = optionalString(args.password);
    const { siteId, driveId } = await resolveFileDriveContext(args, client);

    const endpoint = buildDriveItemEndpoint(
      { itemId, itemPath, siteId, driveId },
      "/createLink",
    );

    const shareData: {
      type: string;
      scope: string;
      expirationDateTime?: string;
      password?: string;
    } = {
      type,
      scope,
    };

    if (expirationDateTime) {
      shareData.expirationDateTime = expirationDateTime;
    }

    if (password) {
      shareData.password = password;
    }

    const response = await client.post<Permission>(endpoint, shareData);

    if (response.success && response.data) {
      const permission = response.data;

      return jsonTextResponse({
        success: true,
        message: "Sharing link created successfully",
        link: {
          id: permission.id,
          url: permission.link?.webUrl,
          type: permission.link?.type,
          scope: permission.link?.scope,
          expirationDateTime: permission.expirationDateTime,
          hasPassword: permission.hasPassword,
        },
      });
    }

    throw new Error("Failed to create sharing link");
  } catch (error) {
    return toolErrorResponse("share_item", error);
  }
}
