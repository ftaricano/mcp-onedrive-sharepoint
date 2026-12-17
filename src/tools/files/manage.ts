/**
 * Item management tools (create folder, move/rename, delete, copy) for OneDrive and SharePoint.
 */

import { type Tool } from "@modelcontextprotocol/sdk/types.js";
import { getGraphClient } from "../../graph/client.js";
import { jsonTextResponse, toolErrorResponse } from "../../graph/contracts.js";
import { type DriveItem } from "../../graph/models.js";
import {
  buildDriveItemEndpoint,
  getDriveRootEndpoint,
} from "../../graph/resource-resolver.js";
import {
  type FileToolArgs,
  optionalBoolean,
  optionalString,
  resolveFileDriveContext,
} from "./shared.js";

// Tool 4: Create folder
export const createFolder: Tool = {
  name: "create_folder",
  description: "Create a new folder in OneDrive or SharePoint",
  inputSchema: {
    type: "object",
    properties: {
      name: {
        type: "string",
        description: "Folder name",
      },
      parentPath: {
        type: "string",
        description: 'Parent folder path (e.g., "/Documents" or "" for root)',
        default: "",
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
    },
    required: ["name"],
  },
};

export async function handleCreateFolder(args: FileToolArgs = {}) {
  try {
    const client = getGraphClient();
    const name = optionalString(args.name);
    const parentPath = optionalString(args.parentPath) ?? "";
    const { siteId, driveId } = await resolveFileDriveContext(args, client);

    const driveRoot = getDriveRootEndpoint({ siteId, driveId });
    const endpoint = parentPath
      ? `${driveRoot}/root:/${parentPath}:/children`
      : `${driveRoot}/root/children`;

    const folderData = {
      name,
      folder: {},
      "@microsoft.graph.conflictBehavior": "rename",
    };

    const response = await client.post<DriveItem>(endpoint, folderData);

    if (response.success && response.data) {
      const folder = response.data;

      return jsonTextResponse({
        success: true,
        message: "Folder created successfully",
        folder: {
          id: folder.id,
          name: folder.name,
          webUrl: folder.webUrl,
          path: folder.parentReference.path + "/" + folder.name,
        },
      });
    }

    throw new Error("Failed to create folder");
  } catch (error) {
    return toolErrorResponse("create_folder", error);
  }
}

// Tool 5: Move/rename item
export const moveItem: Tool = {
  name: "move_item",
  description: "Move or rename a file/folder in OneDrive or SharePoint",
  inputSchema: {
    type: "object",
    properties: {
      itemId: {
        type: "string",
        description: "Item ID to move/rename",
      },
      itemPath: {
        type: "string",
        description: "Alternative: item path to move/rename",
      },
      newName: {
        type: "string",
        description: "New name for the item (optional)",
      },
      parentFolderId: {
        type: "string",
        description: "ID of destination folder (optional)",
      },
      parentFolderPath: {
        type: "string",
        description: "Path of destination folder (optional)",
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
    },
    required: [],
  },
};

export async function handleMoveItem(args: FileToolArgs = {}) {
  try {
    const client = getGraphClient();
    const itemId = optionalString(args.itemId);
    const itemPath = optionalString(args.itemPath);
    const newName = optionalString(args.newName);
    const parentFolderId = optionalString(args.parentFolderId);
    const parentFolderPath = optionalString(args.parentFolderPath);
    const { siteId, driveId } = await resolveFileDriveContext(args, client);

    const endpoint = buildDriveItemEndpoint({
      itemId,
      itemPath,
      siteId,
      driveId,
    });

    const updateData: {
      name?: string;
      parentReference?: { id: string };
    } = {};

    if (newName) {
      updateData.name = newName;
    }

    if (parentFolderId) {
      updateData.parentReference = { id: parentFolderId };
    } else if (parentFolderPath) {
      // Need to resolve folder path to ID first
      const driveRoot = getDriveRootEndpoint({ siteId, driveId });
      const folderEndpoint = `${driveRoot}/root:/${parentFolderPath}`;

      const folderResponse = await client.get<DriveItem>(folderEndpoint);
      if (folderResponse.success && folderResponse.data) {
        updateData.parentReference = { id: folderResponse.data.id };
      }
    }

    const response = await client.patch<DriveItem>(endpoint, updateData);

    if (response.success && response.data) {
      const item = response.data;

      return jsonTextResponse({
        success: true,
        message: "Item moved/renamed successfully",
        item: {
          id: item.id,
          name: item.name,
          webUrl: item.webUrl,
          path: item.parentReference.path + "/" + item.name,
        },
      });
    }

    throw new Error("Failed to move/rename item");
  } catch (error) {
    return toolErrorResponse("move_item", error);
  }
}

// Tool 6: Delete item
export const deleteItem: Tool = {
  name: "delete_item",
  description: "Delete a file or folder from OneDrive or SharePoint",
  inputSchema: {
    type: "object",
    properties: {
      itemId: {
        type: "string",
        description: "Item ID to delete",
      },
      itemPath: {
        type: "string",
        description: "Alternative: item path to delete",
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
      permanent: {
        type: "boolean",
        description: "Permanently delete (bypass recycle bin)",
        default: false,
      },
    },
    required: [],
  },
};

export async function handleDeleteItem(args: FileToolArgs = {}) {
  try {
    const client = getGraphClient();
    const itemId = optionalString(args.itemId);
    const itemPath = optionalString(args.itemPath);
    const permanent = optionalBoolean(args.permanent, false);
    const { siteId, driveId } = await resolveFileDriveContext(args, client);

    const endpoint = buildDriveItemEndpoint({
      itemId,
      itemPath,
      siteId,
      driveId,
    });

    const response = await client.delete(endpoint);

    if (response.success) {
      return jsonTextResponse({
        success: true,
        message: permanent
          ? "Item permanently deleted"
          : "Item moved to recycle bin",
        itemId: itemId || "path-based",
        itemPath: itemPath || "id-based",
      });
    }

    throw new Error("Failed to delete item");
  } catch (error) {
    return toolErrorResponse("delete_item", error);
  }
}

// Tool 10: Copy item
export const copyItem: Tool = {
  name: "copy_item",
  description: "Copy a file or folder in OneDrive or SharePoint",
  inputSchema: {
    type: "object",
    properties: {
      itemId: {
        type: "string",
        description: "Item ID to copy",
      },
      itemPath: {
        type: "string",
        description: "Alternative: item path to copy",
      },
      destinationFolderId: {
        type: "string",
        description: "Destination folder ID",
      },
      destinationFolderPath: {
        type: "string",
        description: "Alternative: destination folder path",
      },
      newName: {
        type: "string",
        description: "New name for the copied item (optional)",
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
      destinationSiteId: {
        type: "string",
        description: "Destination SharePoint site ID (optional)",
      },
    },
    required: [],
  },
};

export async function handleCopyItem(args: FileToolArgs = {}) {
  try {
    const client = getGraphClient();
    const itemId = optionalString(args.itemId);
    const itemPath = optionalString(args.itemPath);
    const destinationFolderId = optionalString(args.destinationFolderId);
    const destinationFolderPath = optionalString(args.destinationFolderPath);
    const newName = optionalString(args.newName);
    const destinationSiteId = optionalString(args.destinationSiteId);
    const { siteId, driveId } = await resolveFileDriveContext(args, client);

    const endpoint = buildDriveItemEndpoint(
      { itemId, itemPath, siteId, driveId },
      "/copy",
    );

    const copyData: {
      parentReference: { id?: string; driveId?: string };
      name?: string;
    } = {
      parentReference: {},
    };

    if (destinationFolderId) {
      copyData.parentReference.id = destinationFolderId;
    } else if (destinationFolderPath) {
      // Resolve destination path to ID
      const destDriveRoot = destinationSiteId
        ? getDriveRootEndpoint({ siteId: destinationSiteId })
        : getDriveRootEndpoint({ siteId, driveId });
      const destEndpoint = `${destDriveRoot}/root:/${destinationFolderPath}`;

      const destResponse = await client.get<DriveItem>(destEndpoint);
      if (destResponse.success && destResponse.data) {
        copyData.parentReference.id = destResponse.data.id;
      }
    }

    if (destinationSiteId) {
      copyData.parentReference.driveId = destinationSiteId;
    }

    if (newName) {
      copyData.name = newName;
    }

    const response = await client.post(endpoint, copyData);

    if (response.success) {
      return jsonTextResponse({
        success: true,
        message: "Item copy initiated successfully",
        note: "Copy operation is asynchronous and may take some time to complete",
        itemId: itemId || "path-based",
        itemPath: itemPath || "id-based",
        destinationFolderId,
        destinationFolderPath,
        newName,
      });
    }

    throw new Error("Failed to copy item");
  } catch (error) {
    return toolErrorResponse("copy_item", error);
  }
}
