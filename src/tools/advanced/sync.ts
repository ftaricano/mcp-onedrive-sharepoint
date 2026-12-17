/**
 * Advanced synchronization and file management tools
 * Optimized for batch operations and large file handling
 */

import { Tool } from "@modelcontextprotocol/sdk/types.js";
import { getGraphClient } from "../../graph/client.js";
import { jsonTextResponse, toolErrorResponse } from "../../graph/contracts.js";
import { createUserFriendlyError } from "../../graph/error-handler.js";
import { DriveItem, GraphResponse, McpResponse } from "../../graph/models.js";
import { getDriveRootEndpoint } from "../../graph/resource-resolver.js";
import { resolveDriveTargetContext } from "../../sharepoint/site-resolver.js";
import {
  ensureParentDirectory,
  resolveLocalPath,
} from "../../utils/local-path.js";
import * as fs from "fs";
import * as path from "path";

type SyncToolArgs = Record<string, unknown>;

interface BatchFileOperationInput {
  operation: string;
  source?: string;
  destination?: string;
  itemId?: string;
  newName?: string;
}

interface BatchFileOperationResult {
  index: number;
  operation: string;
  source?: string;
  destination?: string;
  success?: boolean;
  status?: string;
  itemId?: string;
  size?: number;
  error?: string;
}

function optStr(v: unknown): string | undefined {
  return typeof v === "string" ? v : undefined;
}

function optBool(v: unknown, def: boolean): boolean {
  return typeof v === "boolean" ? v : def;
}

function optStrArray(v: unknown): string[] {
  return Array.isArray(v)
    ? v.filter((item): item is string => typeof item === "string")
    : [];
}

// Tool 1: Sync folder (bidirectional)
export const syncFolder: Tool = {
  name: "sync_folder",
  description:
    "Synchronize a local folder with OneDrive/SharePoint (bidirectional)",
  inputSchema: {
    type: "object",
    properties: {
      localPath: {
        type: "string",
        description: "Local folder path to sync",
      },
      remotePath: {
        type: "string",
        description: "Remote folder path in OneDrive/SharePoint",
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
      direction: {
        type: "string",
        enum: ["upload", "download", "bidirectional"],
        description: "Sync direction",
        default: "bidirectional",
      },
      conflictResolution: {
        type: "string",
        enum: ["local", "remote", "newer", "rename"],
        description: "How to resolve conflicts",
        default: "newer",
      },
      includePatterns: {
        type: "array",
        items: { type: "string" },
        description: 'File patterns to include (e.g., ["*.docx", "*.xlsx"])',
      },
      excludePatterns: {
        type: "array",
        items: { type: "string" },
        description: 'File patterns to exclude (e.g., ["*.tmp", "~*"])',
      },
      deleteOrphans: {
        type: "boolean",
        description: "Delete files that exist only on one side",
        default: false,
      },
    },
    required: ["localPath", "remotePath"],
  },
};

export async function handleSyncFolder(args: SyncToolArgs) {
  try {
    const client = getGraphClient();
    const localPath = optStr(args.localPath) ?? "";
    const remotePath = optStr(args.remotePath) ?? "";
    const direction = optStr(args.direction) ?? "bidirectional";
    const conflictResolution = optStr(args.conflictResolution) ?? "newer";
    const includePatterns = optStrArray(args.includePatterns);
    const excludePatterns = optStrArray(args.excludePatterns);
    const deleteOrphans = optBool(args.deleteOrphans, false);
    const { siteId, driveId } = await resolveDriveTargetContext(
      {
        site: optStr(args.site),
        siteId: optStr(args.siteId),
        siteUrl: optStr(args.siteUrl),
        driveId: optStr(args.driveId),
      },
      client,
    );

    const driveRoot = getDriveRootEndpoint({ siteId, driveId });

    const syncResults = {
      uploaded: [] as Array<{ name: string; size: number; localPath: string }>,
      downloaded: [] as Array<{
        name: string;
        size?: number;
        localPath: string;
      }>,
      skipped: [] as Array<{ name: string; reason: string }>,
      conflicts: [] as Array<{
        name: string;
        resolution: string;
        newName: string;
      }>,
      errors: [] as Array<{ name: string; error: string; operation: string }>,
      deleted: [] as Array<{ name: string; location: string }>,
    };

    const safeLocalPath = resolveLocalPath(localPath);

    // Validate local path
    if (!fs.existsSync(safeLocalPath)) {
      if (direction === "upload") {
        throw new Error(`Local path does not exist: ${safeLocalPath}`);
      } else {
        // Create local directory for download
        fs.mkdirSync(safeLocalPath, { recursive: true });
      }
    }

    // Get remote folder contents
    const remoteEndpoint = `${driveRoot}/root:/${remotePath}:/children`;

    const remoteItems: DriveItem[] = [];
    let nextEndpoint: string | undefined = remoteEndpoint;
    let nextParams: Record<string, string> | undefined = {
      $select: "id,name,size,lastModifiedDateTime,file,folder",
      $top: "1000",
    };

    while (nextEndpoint) {
      const remoteResponse: McpResponse<GraphResponse<DriveItem>> =
        await client.get<GraphResponse<DriveItem>>(nextEndpoint, nextParams);

      if (!remoteResponse.success || !remoteResponse.data) {
        break;
      }

      remoteItems.push(...(remoteResponse.data.value || []));
      nextEndpoint = remoteResponse.data["@odata.nextLink"];
      nextParams = undefined;
    }

    // Get local folder contents
    const localItems = fs.readdirSync(safeLocalPath, { withFileTypes: true });

    // Create maps for comparison
    const remoteMap = new Map<string, DriveItem>(
      remoteItems.map((item) => [item.name, item]),
    );
    const localMap = new Map(localItems.map((item) => [item.name, item]));

    // Helper function to check file patterns
    const matchesPattern = (filename: string, patterns: string[]): boolean => {
      if (patterns.length === 0) return true;
      return patterns.some((pattern) => {
        const regex = new RegExp(
          pattern.replace(/\*/g, ".*").replace(/\?/g, "."),
        );
        return regex.test(filename);
      });
    };

    // Process uploads (local → remote)
    if (direction === "upload" || direction === "bidirectional") {
      for (const localItem of localItems) {
        if (localItem.isDirectory()) continue; // Skip directories for now

        const filename = localItem.name;

        // Check patterns
        if (
          includePatterns.length > 0 &&
          !matchesPattern(filename, includePatterns)
        ) {
          syncResults.skipped.push({
            name: filename,
            reason: "Not in include pattern",
          });
          continue;
        }
        if (
          excludePatterns.length > 0 &&
          matchesPattern(filename, excludePatterns)
        ) {
          syncResults.skipped.push({
            name: filename,
            reason: "In exclude pattern",
          });
          continue;
        }

        const localFilePath = resolveLocalPath(
          path.join(safeLocalPath, filename),
        );
        const localStats = fs.statSync(localFilePath);
        const remoteItem = remoteMap.get(filename);

        // Determine if upload is needed
        let shouldUpload = false;
        if (!remoteItem) {
          shouldUpload = true;
        } else if (remoteItem.file) {
          const remoteModified = new Date(remoteItem.lastModifiedDateTime);
          const localModified = localStats.mtime;

          switch (conflictResolution) {
            case "local":
              shouldUpload = true;
              break;
            case "remote":
              shouldUpload = false;
              break;
            case "newer":
              shouldUpload = localModified > remoteModified;
              break;
            case "rename": {
              const baseName = path.basename(filename, path.extname(filename));
              const ext = path.extname(filename);
              const newName = `${baseName}_local_${Date.now()}${ext}`;
              syncResults.conflicts.push({
                name: filename,
                resolution: "renamed",
                newName,
              });
              shouldUpload = true;
              break;
            }
          }
        }

        if (shouldUpload) {
          try {
            const uploadName =
              conflictResolution === "rename" && remoteItem
                ? `${path.basename(filename, path.extname(filename))}_local_${Date.now()}${path.extname(filename)}`
                : filename;
            const uploadEndpoint = `${driveRoot}/root:/${remotePath}/${uploadName}:/content`;

            const uploadResponse = await client.uploadFile(
              uploadEndpoint,
              localFilePath,
              uploadName,
              {
                conflictBehavior:
                  conflictResolution === "rename" ? "rename" : "replace",
              },
            );

            if (uploadResponse.success) {
              syncResults.uploaded.push({
                name: uploadName,
                size: localStats.size,
                localPath: localFilePath,
              });
            }
          } catch (error) {
            syncResults.errors.push({
              name: filename,
              error: createUserFriendlyError(error),
              operation: "upload",
            });
          }
        }
      }
    }

    // Process downloads (remote → local)
    if (direction === "download" || direction === "bidirectional") {
      for (const remoteItem of remoteItems) {
        if (!remoteItem.file) continue; // Skip folders for now

        const filename = remoteItem.name;

        // Check patterns
        if (
          includePatterns.length > 0 &&
          !matchesPattern(filename, includePatterns)
        ) {
          syncResults.skipped.push({
            name: filename,
            reason: "Not in include pattern",
          });
          continue;
        }
        if (
          excludePatterns.length > 0 &&
          matchesPattern(filename, excludePatterns)
        ) {
          syncResults.skipped.push({
            name: filename,
            reason: "In exclude pattern",
          });
          continue;
        }

        let localFilePath = resolveLocalPath(
          path.join(safeLocalPath, filename),
        );
        const localExists = fs.existsSync(localFilePath);

        // Determine if download is needed
        let shouldDownload = false;
        if (!localExists) {
          shouldDownload = true;
        } else {
          const localStats = fs.statSync(localFilePath);
          const remoteModified = new Date(remoteItem.lastModifiedDateTime);
          const localModified = localStats.mtime;

          switch (conflictResolution) {
            case "remote":
              shouldDownload = true;
              break;
            case "local":
              shouldDownload = false;
              break;
            case "newer":
              shouldDownload = remoteModified > localModified;
              break;
            case "rename": {
              const baseName = path.basename(filename, path.extname(filename));
              const ext = path.extname(filename);
              const newName = `${baseName}_remote_${Date.now()}${ext}`;
              localFilePath = resolveLocalPath(
                path.join(safeLocalPath, newName),
              );
              syncResults.conflicts.push({
                name: filename,
                resolution: "renamed",
                newName,
              });
              shouldDownload = true;
              break;
            }
          }
        }

        if (shouldDownload) {
          try {
            const downloadEndpoint = `${driveRoot}/items/${remoteItem.id}/content`;

            const downloadResponse =
              await client.downloadFile(downloadEndpoint);

            if (downloadResponse.success && downloadResponse.data) {
              ensureParentDirectory(localFilePath);
              fs.writeFileSync(localFilePath, downloadResponse.data as Buffer);

              // Preserve modification time
              const remoteModified = new Date(remoteItem.lastModifiedDateTime);
              fs.utimesSync(localFilePath, remoteModified, remoteModified);

              syncResults.downloaded.push({
                name: filename,
                size: remoteItem.size,
                localPath: localFilePath,
              });
            }
          } catch (error) {
            syncResults.errors.push({
              name: filename,
              error: createUserFriendlyError(error),
              operation: "download",
            });
          }
        }
      }
    }

    // Handle orphan deletion if requested
    if (deleteOrphans) {
      // Delete local orphans
      if (direction === "download" || direction === "bidirectional") {
        for (const localItem of localItems) {
          if (!remoteMap.has(localItem.name)) {
            const localFilePath = resolveLocalPath(
              path.join(safeLocalPath, localItem.name),
            );
            try {
              if (localItem.isDirectory()) {
                fs.rmSync(localFilePath, { recursive: true });
              } else {
                fs.unlinkSync(localFilePath);
              }
              syncResults.deleted.push({
                name: localItem.name,
                location: "local",
              });
            } catch (error) {
              syncResults.errors.push({
                name: localItem.name,
                error: createUserFriendlyError(error),
                operation: "delete_local",
              });
            }
          }
        }
      }

      // Delete remote orphans
      if (direction === "upload" || direction === "bidirectional") {
        for (const remoteItem of remoteItems) {
          if (!localMap.has(remoteItem.name)) {
            try {
              const deleteEndpoint = `${driveRoot}/items/${remoteItem.id}`;

              await client.delete(deleteEndpoint);

              syncResults.deleted.push({
                name: remoteItem.name,
                location: "remote",
              });
            } catch (error) {
              syncResults.errors.push({
                name: remoteItem.name,
                error: createUserFriendlyError(error),
                operation: "delete_remote",
              });
            }
          }
        }
      }
    }

    return jsonTextResponse({
      success: true,
      localPath,
      remotePath,
      direction,
      conflictResolution,
      summary: {
        uploaded: syncResults.uploaded.length,
        downloaded: syncResults.downloaded.length,
        skipped: syncResults.skipped.length,
        conflicts: syncResults.conflicts.length,
        deleted: syncResults.deleted.length,
        errors: syncResults.errors.length,
      },
      details: syncResults,
    });
  } catch (error) {
    return toolErrorResponse("sync_folder", error);
  }
}

// Tool 2: Batch file operations
export const batchFileOperations: Tool = {
  name: "batch_file_operations",
  description: "Perform multiple file operations in a single batch",
  inputSchema: {
    type: "object",
    properties: {
      operations: {
        type: "array",
        items: {
          type: "object",
          properties: {
            operation: {
              type: "string",
              enum: ["upload", "download", "move", "copy", "delete", "rename"],
              description: "Operation type",
            },
            source: {
              type: "string",
              description: "Source path (local for upload, remote for others)",
            },
            destination: {
              type: "string",
              description: "Destination path",
            },
            itemId: {
              type: "string",
              description: "Item ID (for operations on existing items)",
            },
            newName: {
              type: "string",
              description: "New name (for rename operation)",
            },
          },
          required: ["operation"],
        },
        description: "Array of operations to perform",
        maxItems: 50,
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
      stopOnError: {
        type: "boolean",
        description: "Stop processing if an operation fails",
        default: false,
      },
      parallel: {
        type: "boolean",
        description:
          "Execute operations in parallel (faster but may hit rate limits)",
        default: false,
      },
    },
    required: ["operations"],
  },
};

export async function handleBatchFileOperations(args: SyncToolArgs) {
  try {
    const client = getGraphClient();
    const operations = Array.isArray(args.operations)
      ? (args.operations as BatchFileOperationInput[])
      : undefined;
    const stopOnError = optBool(args.stopOnError, false);
    const parallel = optBool(args.parallel, false);
    const { siteId, driveId } = await resolveDriveTargetContext(
      {
        site: optStr(args.site),
        siteId: optStr(args.siteId),
        siteUrl: optStr(args.siteUrl),
        driveId: optStr(args.driveId),
      },
      client,
    );

    const driveRoot = getDriveRootEndpoint({ siteId, driveId });

    if (!operations || operations.length === 0) {
      throw new Error("At least one operation is required");
    }

    if (operations.length > 50) {
      throw new Error("Maximum 50 operations allowed per batch");
    }

    const results: BatchFileOperationResult[] = [];

    const processOperation = async (
      op: BatchFileOperationInput,
      index: number,
    ): Promise<BatchFileOperationResult> => {
      const result: BatchFileOperationResult = {
        index,
        operation: op.operation,
        source: op.source,
        destination: op.destination,
      };

      try {
        switch (op.operation) {
          case "upload": {
            if (!op.source || !op.destination) {
              throw new Error("Source and destination required for upload");
            }

            // op.source is a LOCAL file read from disk -> sandbox it.
            // op.destination is a REMOTE Graph path -> leave raw.
            const safeSource = resolveLocalPath(op.source, { mustExist: true });

            const uploadEndpoint = `${driveRoot}/root:/${op.destination}:/content`;

            const response = await client.uploadFile(
              uploadEndpoint,
              safeSource,
              path.basename(op.destination),
              { conflictBehavior: "rename" },
            );

            result.success = response.success;
            if (response.data) {
              result.itemId = response.data.id;
            }
            break;
          }

          case "download": {
            if (!op.source || !op.destination) {
              throw new Error("Source and destination required for download");
            }

            // op.source is a REMOTE Graph path -> leave raw.
            // op.destination is a LOCAL file written to disk -> sandbox it.
            const downloadEndpoint = op.itemId
              ? `${driveRoot}/items/${op.itemId}/content`
              : `${driveRoot}/root:/${op.source}:/content`;

            const response = await client.downloadFile(downloadEndpoint);

            if (response.success && response.data) {
              const safeDestination = resolveLocalPath(op.destination);
              fs.writeFileSync(safeDestination, response.data as Buffer);
              result.success = true;
              result.size = (response.data as Buffer).length;
            }
            break;
          }

          case "move": {
            if (!op.itemId || !op.destination) {
              throw new Error("ItemId and destination required for move");
            }

            const moveEndpoint = `${driveRoot}/items/${op.itemId}`;

            const response = await client.patch(moveEndpoint, {
              parentReference: { path: op.destination },
            });

            result.success = response.success;
            break;
          }

          case "copy": {
            if (!op.itemId || !op.destination) {
              throw new Error("ItemId and destination required for copy");
            }

            const copyEndpoint = `${driveRoot}/items/${op.itemId}/copy`;

            const response = await client.post(copyEndpoint, {
              parentReference: { path: op.destination },
              name: op.newName || undefined,
            });

            result.success = response.success;
            break;
          }

          case "delete": {
            if (!op.itemId && !op.source) {
              throw new Error("ItemId or source required for delete");
            }

            const deleteEndpoint = op.itemId
              ? `${driveRoot}/items/${op.itemId}`
              : `${driveRoot}/root:/${op.source}`;

            const response = await client.delete(deleteEndpoint);
            result.success = response.success;
            break;
          }

          case "rename": {
            if (!op.itemId || !op.newName) {
              throw new Error("ItemId and newName required for rename");
            }

            const renameEndpoint = `${driveRoot}/items/${op.itemId}`;

            const response = await client.patch(renameEndpoint, {
              name: op.newName,
            });

            result.success = response.success;
            break;
          }

          default:
            throw new Error(`Unknown operation: ${op.operation}`);
        }

        result.status = "completed";
      } catch (error) {
        result.success = false;
        result.status = "failed";
        result.error = createUserFriendlyError(error);

        if (stopOnError) {
          throw error;
        }
      }

      return result;
    };

    if (parallel) {
      // Process operations in parallel
      const promises = operations.map(
        (op: BatchFileOperationInput, index: number) =>
          processOperation(op, index),
      );
      const parallelResults = await Promise.allSettled(promises);

      parallelResults.forEach((promiseResult, index) => {
        if (promiseResult.status === "fulfilled") {
          results.push(promiseResult.value);
        } else {
          results.push({
            index,
            operation: operations[index].operation,
            success: false,
            status: "failed",
            error: promiseResult.reason?.message || "Unknown error",
          });
        }
      });
    } else {
      // Process operations sequentially
      for (let i = 0; i < operations.length; i++) {
        const result = await processOperation(operations[i], i);
        results.push(result);

        if (!result.success && stopOnError) {
          break;
        }
      }
    }

    const summary = {
      total: results.length,
      successful: results.filter((r) => r.success).length,
      failed: results.filter((r) => !r.success).length,
      parallel,
      stopOnError,
    };

    return jsonTextResponse({
      success: summary.failed === 0,
      summary,
      results,
    });
  } catch (error) {
    return toolErrorResponse("batch_file_operations", error);
  }
}

// Export all sync tools and handlers
export const syncTools = [syncFolder, batchFileOperations];

export const syncHandlers = {
  sync_folder: handleSyncFolder,
  batch_file_operations: handleBatchFileOperations,
};
