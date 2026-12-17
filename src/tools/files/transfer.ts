/**
 * File transfer (download and upload) tools for OneDrive and SharePoint.
 */

import { type Tool } from "@modelcontextprotocol/sdk/types.js";
import { stat } from "node:fs/promises";
import { basename } from "node:path";
import {
  getGraphClient,
  parseUploadRetryPolicy,
  SINGLE_ATTEMPT_MAX_BYTES,
} from "../../graph/client.js";
import {
  jsonTextErrorResponse,
  jsonTextResponse,
  toolErrorResponse,
} from "../../graph/contracts.js";
import { GraphApiError } from "../../graph/error-handler.js";
import { type DriveItem } from "../../graph/models.js";
import {
  buildDriveItemEndpoint,
  describeDriveTarget,
  getDriveRootEndpoint,
} from "../../graph/resource-resolver.js";
import {
  ensureParentDirectory,
  resolveLocalPath,
} from "../../utils/local-path.js";
import {
  computeBufferSha256,
  hashLocalFileSha256,
  parseUploadVerify,
  verifyUploadedItem,
  writeAndVerifyDownloadedFile,
} from "./integrity.js";
import {
  type FileToolArgs,
  optionalString,
  resolveFileDriveContext,
} from "./shared.js";

// Tool 2: Download file
export const downloadFile: Tool = {
  name: "download_file",
  description: "Download a file from OneDrive or SharePoint",
  inputSchema: {
    type: "object",
    properties: {
      fileId: {
        type: "string",
        description: "File item ID",
      },
      filePath: {
        type: "string",
        description: 'Alternative: file path (e.g., "/Documents/report.xlsx")',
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
      outputPath: {
        type: "string",
        description: "Local path to save the file (optional)",
      },
    },
    required: [],
  },
};

export async function handleDownloadFile(args: FileToolArgs = {}) {
  try {
    if (args.outputPath !== undefined && typeof args.outputPath !== "string") {
      throw new GraphApiError(
        {
          error: {
            code: "InvalidRequest",
            message: 'Invalid "outputPath": expected a string.',
          },
        },
        "download_file",
        400,
      );
    }
    const client = getGraphClient();
    const fileId = optionalString(args.fileId);
    const filePath = optionalString(args.filePath);
    const outputPath = args.outputPath;
    const { siteId, driveId, resolvedSite } = await resolveFileDriveContext(
      args,
      client,
    );
    const endpoint = buildDriveItemEndpoint(
      { itemId: fileId, itemPath: filePath, siteId, driveId },
      "/content",
    );

    const metadataResponse = await client.get<DriveItem>(
      buildDriveItemEndpoint({
        itemId: fileId,
        itemPath: filePath,
        siteId,
        driveId,
      }),
      { $select: "id,name,eTag,cTag" },
    );
    if (!metadataResponse.success || !metadataResponse.data) {
      throw new Error("Failed to read download metadata");
    }
    const item = metadataResponse.data;
    const file = {
      id: item.id,
      name: item.name,
      eTag: item.eTag ?? null,
      cTag: item.cTag ?? null,
    };
    const response = await client.downloadFile(endpoint, {
      headers: item.eTag ? { "If-Match": item.eTag } : undefined,
    });

    if (response.success && response.data) {
      const buffer = Buffer.isBuffer(response.data)
        ? response.data
        : Buffer.from(response.data);

      if (outputPath) {
        const safeOutputPath = resolveLocalPath(outputPath);
        ensureParentDirectory(safeOutputPath);
        const { sha256, size } = await writeAndVerifyDownloadedFile(
          safeOutputPath,
          buffer,
        );

        return jsonTextResponse({
          success: true,
          target: describeDriveTarget({ siteId, driveId }),
          site: resolvedSite,
          file,
          message: `File downloaded successfully to ${safeOutputPath}`,
          size,
          sha256,
          path: safeOutputPath,
        });
      } else {
        const sha256 = computeBufferSha256(buffer);

        return jsonTextResponse({
          success: true,
          target: describeDriveTarget({ siteId, driveId }),
          site: resolvedSite,
          file,
          message: "File downloaded successfully",
          size: buffer.length,
          sha256,
          contentType: "application/octet-stream",
          data: `<${buffer.length} bytes of binary data>`,
        });
      }
    }

    throw new Error("Failed to download file");
  } catch (error) {
    return toolErrorResponse("download_file", error);
  }
}

// Tool 3: Upload file
export const uploadFile: Tool = {
  name: "upload_file",
  description: "Upload a file to OneDrive or SharePoint",
  inputSchema: {
    type: "object",
    properties: {
      localPath: {
        type: "string",
        description: "Local file path to upload",
      },
      remotePath: {
        type: "string",
        description:
          'Remote path where to upload (e.g., "/Documents/report.xlsx")',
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
      retryPolicy: {
        type: "string",
        enum: ["default", "single-attempt"],
        default: "default",
        description:
          "Upload retry policy; single-attempt requires a file smaller than 4 MiB and an existing destination folder",
      },
      conflictBehavior: {
        type: "string",
        enum: ["fail", "replace", "rename"],
        description: "What to do if file already exists",
        default: "rename",
      },
      verify: {
        type: "boolean",
        description:
          "Perform read-after-write verification after upload (checks remote size, eTag, cTag, and sha256Hash when available)",
        default: false,
      },
    },
    required: ["localPath", "remotePath"],
  },
};

export async function handleUploadFile(args: FileToolArgs = {}) {
  try {
    const retryPolicy = parseUploadRetryPolicy(args.retryPolicy);
    const verify = parseUploadVerify(args.verify);
    const client = getGraphClient();
    const localPath = optionalString(args.localPath) ?? "";
    const remotePath = optionalString(args.remotePath) ?? "";
    const conflictBehavior =
      args.conflictBehavior === "fail" ||
      args.conflictBehavior === "replace" ||
      args.conflictBehavior === "rename"
        ? args.conflictBehavior
        : "rename";
    // Validate before path preparation can create a folder or upload session.
    let safeLocalPath: string | undefined;
    if (retryPolicy === "single-attempt") {
      safeLocalPath = resolveLocalPath(localPath, { mustExist: true });
      const stats = await stat(safeLocalPath);
      if (!stats.isFile()) {
        throw new GraphApiError(
          {
            error: {
              code: "InvalidRequest",
              message: "Local path must reference a regular file.",
            },
          },
          "upload_file",
          400,
        );
      }
      if (stats.size >= SINGLE_ATTEMPT_MAX_BYTES) {
        throw new Error("single-attempt requires a file smaller than 4 MiB");
      }
    }
    const { siteId, driveId, resolvedSite } = await resolveFileDriveContext(
      args,
      client,
    );

    // Import path helper utilities
    const { prepareUploadPath, analyzePath } = await import(
      "../utils/path-helper.js"
    );

    // Prepare and sanitize the upload path
    // single-attempt requires existing folders: preparation must not add POSTs.
    const sanitizedPath =
      retryPolicy === "single-attempt"
        ? analyzePath(remotePath).sanitizedPath
        : undefined;
    const pathPrep =
      sanitizedPath !== undefined
        ? {
            success: true,
            sanitizedPath,
            originalPath: remotePath,
            changes:
              sanitizedPath ===
              remotePath.replace(/^\/+|\/+$/g, "").replace(/\/+/g, "/")
                ? []
                : [`Path sanitized: "${remotePath}" → "${sanitizedPath}"`],
            error: undefined,
          }
        : await prepareUploadPath(remotePath, siteId, driveId);

    if (!pathPrep.success) {
      return jsonTextErrorResponse({
        success: false,
        error: "Path preparation failed",
        details: pathPrep.error,
        originalPath: remotePath,
        changes: pathPrep.changes,
      });
    }

    // Use the sanitized path for upload
    const endpoint = `${getDriveRootEndpoint({ siteId, driveId })}/root:/${pathPrep.sanitizedPath}:/content`;

    const fileName = basename(pathPrep.sanitizedPath);

    safeLocalPath ??= resolveLocalPath(localPath, { mustExist: true });
    const { sha256: localSha256, size: localSize } =
      await hashLocalFileSha256(safeLocalPath);
    if (
      retryPolicy === "single-attempt" &&
      localSize >= SINGLE_ATTEMPT_MAX_BYTES
    ) {
      throw new Error("single-attempt requires a file smaller than 4 MiB");
    }

    const response = await client.uploadFile(
      endpoint,
      safeLocalPath,
      fileName,
      {
        conflictBehavior,
        retryPolicy,
      },
    );

    if (response.success && response.data) {
      const item = response.data as DriveItem;
      const verification = verify
        ? await verifyUploadedItem(client, {
            item,
            localSha256,
            localSize,
            siteId,
            driveId,
          })
        : undefined;

      return jsonTextResponse({
        success: true,
        message: "File uploaded successfully",
        target: describeDriveTarget({ siteId, driveId }),
        site: resolvedSite,
        pathChanges: pathPrep.changes,
        originalPath: pathPrep.originalPath,
        finalPath: pathPrep.sanitizedPath,
        localSha256,
        localSize,
        file: {
          id: item.id,
          name: item.name,
          size: item.size,
          webUrl: item.webUrl,
          lastModified: item.lastModifiedDateTime,
          eTag: item.eTag ?? null,
          cTag: item.cTag ?? null,
        },
        ...(verification ? { verification } : {}),
      });
    }

    throw new Error("Failed to upload file");
  } catch (error) {
    return toolErrorResponse("upload_file", error);
  }
}
