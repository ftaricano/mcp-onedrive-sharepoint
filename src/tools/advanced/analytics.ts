/**
 * Storage analytics and version management tools
 * Advanced features for storage optimization and file versioning
 */

import { Tool } from "@modelcontextprotocol/sdk/types.js";
import { getGraphClient } from "../../graph/client.js";
import { jsonTextResponse, toolErrorResponse } from "../../graph/contracts.js";
import { DriveItem, Drive, GraphResponse } from "../../graph/models.js";
import { createUserFriendlyError } from "../../graph/error-handler.js";
import { getDriveRootEndpoint } from "../../graph/resource-resolver.js";
import { resolveDriveTargetContext } from "../../sharepoint/site-resolver.js";

type AnalyticsToolArgs = Record<string, unknown>;

interface LargeFileEntry {
  id: string;
  name: string;
  size: number;
  sizeMB: number;
  lastModified: string;
  webUrl: string;
}

interface OldFileEntry {
  id: string;
  name: string;
  size?: number;
  lastModified: string;
  daysSinceModified: number;
  webUrl: string;
}

interface DuplicateFileEntry {
  id: string;
  name: string;
  size?: number;
  path?: string;
  lastModified: string;
}

interface VersionedFileEntry {
  id: string;
  name: string;
  currentSize?: number;
  versionCount: number;
  totalVersionSize: number;
  oldestVersion?: string;
}

interface FileTypeStats {
  count: number;
  size: number;
}

interface AnalyticsSummaryData {
  totalSize: number;
  fileCount: number;
  folderCount: number;
  largeFiles: LargeFileEntry[];
  oldFiles: OldFileEntry[];
  fileTypes: Record<string, FileTypeStats>;
  duplicates: Map<string, DuplicateFileEntry[]>;
  versionedFiles: VersionedFileEntry[];
}

interface DriveItemVersion {
  id: string;
  version?: string;
  size?: number;
  lastModifiedDateTime: string;
  lastModifiedBy?: {
    user?: {
      displayName?: string;
    };
  };
}

function optStr(v: unknown): string | undefined {
  return typeof v === "string" ? v : undefined;
}

function optBool(v: unknown, def: boolean): boolean {
  return typeof v === "boolean" ? v : def;
}

function optNum(v: unknown, def: number): number {
  return typeof v === "number" ? v : def;
}

// Tool 1: Storage analytics
export const storageAnalytics: Tool = {
  name: "storage_analytics",
  description:
    "Analyze storage usage patterns and identify optimization opportunities",
  inputSchema: {
    type: "object",
    properties: {
      siteId: {
        type: "string",
        description:
          "SharePoint site ID (optional, defaults to personal drive)",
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
      analysisType: {
        type: "string",
        enum: [
          "summary",
          "detailed",
          "duplicates",
          "large_files",
          "old_files",
          "file_types",
        ],
        description: "Type of analysis to perform",
        default: "summary",
      },
      path: {
        type: "string",
        description: "Specific path to analyze (optional, defaults to root)",
      },
      thresholds: {
        type: "object",
        properties: {
          largeFileSize: {
            type: "number",
            description: "Size in MB to consider a file large",
            default: 100,
          },
          oldFileDays: {
            type: "number",
            description: "Days since last modified to consider a file old",
            default: 365,
          },
        },
      },
      includeVersions: {
        type: "boolean",
        description: "Include version history in size calculations",
        default: false,
      },
    },
  },
};

export async function handleStorageAnalytics(args: AnalyticsToolArgs) {
  try {
    const client = getGraphClient();
    const analysisType = optStr(args.analysisType) ?? "summary";
    const path = optStr(args.path) ?? "";
    const rawThresholds =
      args.thresholds && typeof args.thresholds === "object"
        ? (args.thresholds as Record<string, unknown>)
        : {};
    const thresholds = {
      largeFileSize: optNum(rawThresholds.largeFileSize, 100),
      oldFileDays: optNum(rawThresholds.oldFileDays, 365),
    };
    const includeVersions = optBool(args.includeVersions, false);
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

    const results: Record<string, unknown> = {
      analysisType,
      timestamp: new Date().toISOString(),
      path: path || "root",
    };

    // Get drive information
    const driveEndpoint = driveRoot;
    const driveResponse = await client.get<Drive>(driveEndpoint);

    if (!driveResponse.success || !driveResponse.data) {
      throw new Error("Failed to get drive information");
    }

    const drive = driveResponse.data;
    results.drive = {
      id: drive.id,
      name: drive.name,
      type: drive.driveType,
      quota: drive.quota
        ? {
            total: drive.quota.total,
            used: drive.quota.used,
            remaining: drive.quota.remaining,
            usedPercentage: drive.quota.total
              ? Math.round((drive.quota.used / drive.quota.total) * 100)
              : 0,
          }
        : null,
    };

    // Get items based on path
    const itemsEndpoint = path
      ? `${driveRoot}/root:/${path}:/children`
      : `${driveRoot}/root/children`;

    // Recursive function to analyze items
    const analyzeItems = async (
      endpoint: string,
      depth: number = 0,
    ): Promise<AnalyticsSummaryData> => {
      const analytics: AnalyticsSummaryData = {
        totalSize: 0,
        fileCount: 0,
        folderCount: 0,
        largeFiles: [],
        oldFiles: [],
        fileTypes: {},
        duplicates: new Map<string, DuplicateFileEntry[]>(),
        versionedFiles: [],
      };

      const response = await client.get<GraphResponse<DriveItem>>(endpoint, {
        $select:
          "id,name,size,file,folder,lastModifiedDateTime,createdDateTime,webUrl",
        $top: "1000",
      });

      if (!response.success || !response.data) {
        return analytics;
      }

      const items = response.data.value || [];
      const now = Date.now();
      const oldThreshold = now - thresholds.oldFileDays * 24 * 60 * 60 * 1000;
      const largeSizeThreshold = thresholds.largeFileSize * 1024 * 1024;

      for (const item of items) {
        if (item.file) {
          // File analytics
          analytics.fileCount++;
          analytics.totalSize += item.size || 0;

          // File type analysis
          const ext =
            item.name.split(".").pop()?.toLowerCase() || "no_extension";
          if (!analytics.fileTypes[ext]) {
            analytics.fileTypes[ext] = { count: 0, size: 0 };
          }
          analytics.fileTypes[ext].count++;
          analytics.fileTypes[ext].size += item.size || 0;

          // Large files
          if (item.size && item.size > largeSizeThreshold) {
            analytics.largeFiles.push({
              id: item.id,
              name: item.name,
              size: item.size,
              sizeMB: Math.round(item.size / (1024 * 1024)),
              lastModified: item.lastModifiedDateTime,
              webUrl: item.webUrl,
            });
          }

          // Old files
          const lastModified = new Date(item.lastModifiedDateTime).getTime();
          if (lastModified < oldThreshold) {
            analytics.oldFiles.push({
              id: item.id,
              name: item.name,
              size: item.size,
              lastModified: item.lastModifiedDateTime,
              daysSinceModified: Math.floor(
                (now - lastModified) / (24 * 60 * 60 * 1000),
              ),
              webUrl: item.webUrl,
            });
          }

          // Check for duplicates (by name and size)
          const duplicateKey = `${item.name}_${item.size}`;
          if (!analytics.duplicates.has(duplicateKey)) {
            analytics.duplicates.set(duplicateKey, []);
          }
          analytics.duplicates.get(duplicateKey)!.push({
            id: item.id,
            name: item.name,
            size: item.size,
            path: item.parentReference?.path,
            lastModified: item.lastModifiedDateTime,
          });

          // Version analysis if requested
          if (includeVersions) {
            try {
              const versionsEndpoint = `${driveRoot}/items/${item.id}/versions`;

              const versionsResponse =
                await client.get<GraphResponse<DriveItemVersion>>(
                  versionsEndpoint,
                );
              if (versionsResponse.success && versionsResponse.data) {
                const versions = versionsResponse.data.value || [];
                if (versions.length > 1) {
                  const versionSizes = versions.reduce(
                    (sum: number, v: DriveItemVersion) => sum + (v.size || 0),
                    0,
                  );
                  analytics.versionedFiles.push({
                    id: item.id,
                    name: item.name,
                    currentSize: item.size,
                    versionCount: versions.length,
                    totalVersionSize: versionSizes,
                    oldestVersion:
                      versions[versions.length - 1]?.lastModifiedDateTime,
                  });
                }
              }
            } catch {
              // Skip version analysis for this file
            }
          }
        } else if (item.folder) {
          // Folder analytics
          analytics.folderCount++;

          // Recursively analyze subfolders if doing detailed analysis
          if (analysisType === "detailed" && depth < 3) {
            const subfolderEndpoint = `${driveRoot}/items/${item.id}/children`;

            const subAnalytics = await analyzeItems(
              subfolderEndpoint,
              depth + 1,
            );

            // Merge results
            analytics.totalSize += subAnalytics.totalSize;
            analytics.fileCount += subAnalytics.fileCount;
            analytics.folderCount += subAnalytics.folderCount;
            analytics.largeFiles.push(...subAnalytics.largeFiles);
            analytics.oldFiles.push(...subAnalytics.oldFiles);

            // Merge file types
            for (const [ext, data] of Object.entries(subAnalytics.fileTypes)) {
              if (!analytics.fileTypes[ext]) {
                analytics.fileTypes[ext] = { count: 0, size: 0 };
              }
              analytics.fileTypes[ext].count += data.count;
              analytics.fileTypes[ext].size += data.size;
            }

            // Merge duplicates
            for (const [key, files] of subAnalytics.duplicates) {
              if (!analytics.duplicates.has(key)) {
                analytics.duplicates.set(key, []);
              }
              analytics.duplicates.get(key)!.push(...files);
            }

            analytics.versionedFiles.push(...subAnalytics.versionedFiles);
          }
        }
      }

      return analytics;
    };

    const analytics = await analyzeItems(itemsEndpoint);

    // Process results based on analysis type
    switch (analysisType) {
      case "summary":
        results.summary = {
          totalFiles: analytics.fileCount,
          totalFolders: analytics.folderCount,
          totalSize: analytics.totalSize,
          totalSizeMB: Math.round(analytics.totalSize / (1024 * 1024)),
          largeFilesCount: analytics.largeFiles.length,
          oldFilesCount: analytics.oldFiles.length,
          topFileTypes: Object.entries(analytics.fileTypes)
            .sort((a, b) => b[1].size - a[1].size)
            .slice(0, 10)
            .map(([ext, data]) => ({
              extension: ext,
              count: data.count,
              totalSizeMB: Math.round(data.size / (1024 * 1024)),
            })),
        };
        break;

      case "detailed":
        results.detailed = {
          ...analytics,
          duplicates: Array.from(analytics.duplicates.entries())
            .filter(([, files]) => files.length > 1)
            .map(([key, files]) => ({
              key,
              count: files.length,
              totalSize: (files[0].size || 0) * files.length,
              files,
            })),
        };
        break;

      case "duplicates": {
        const duplicates = Array.from(analytics.duplicates.entries())
          .filter(([, files]) => files.length > 1)
          .map(([, files]) => ({
            name: files[0].name,
            duplicateCount: files.length,
            sizeEach: files[0].size,
            totalWastedSpace: (files[0].size || 0) * (files.length - 1),
            locations: files.map((f) => ({
              id: f.id,
              path: f.path,
              lastModified: f.lastModified,
            })),
          }))
          .sort((a, b) => b.totalWastedSpace - a.totalWastedSpace);

        results.duplicates = {
          totalDuplicateSets: duplicates.length,
          totalWastedSpace: duplicates.reduce(
            (sum, d) => sum + d.totalWastedSpace,
            0,
          ),
          duplicates: duplicates.slice(0, 50), // Top 50 duplicates
        };
        break;
      }

      case "large_files":
        results.largeFiles = {
          threshold: thresholds.largeFileSize,
          count: analytics.largeFiles.length,
          totalSize: analytics.largeFiles.reduce((sum, f) => sum + f.size, 0),
          files: analytics.largeFiles
            .sort((a, b) => b.size - a.size)
            .slice(0, 100), // Top 100 large files
        };
        break;

      case "old_files":
        results.oldFiles = {
          thresholdDays: thresholds.oldFileDays,
          count: analytics.oldFiles.length,
          totalSize: analytics.oldFiles.reduce(
            (sum, f) => sum + (f.size || 0),
            0,
          ),
          files: analytics.oldFiles
            .sort((a, b) => b.daysSinceModified - a.daysSinceModified)
            .slice(0, 100), // Top 100 old files
        };
        break;

      case "file_types": {
        const sortedTypes = Object.entries(analytics.fileTypes)
          .map(([ext, data]) => ({
            extension: ext,
            count: data.count,
            totalSize: data.size,
            totalSizeMB: Math.round(data.size / (1024 * 1024)),
            averageSizeMB: Math.round(data.size / data.count / (1024 * 1024)),
          }))
          .sort((a, b) => b.totalSize - a.totalSize);

        results.fileTypes = {
          totalTypes: sortedTypes.length,
          topBySize: sortedTypes.slice(0, 20),
          topByCount: [...sortedTypes]
            .sort((a, b) => b.count - a.count)
            .slice(0, 20),
        };
        break;
      }
    }

    // Add version analysis if included
    if (includeVersions && analytics.versionedFiles.length > 0) {
      results.versions = {
        filesWithVersions: analytics.versionedFiles.length,
        totalVersionSpace: analytics.versionedFiles.reduce(
          (sum, f) => sum + f.totalVersionSize,
          0,
        ),
        topVersionedFiles: analytics.versionedFiles
          .sort((a, b) => b.totalVersionSize - a.totalVersionSize)
          .slice(0, 20),
      };
    }

    return jsonTextResponse(results);
  } catch (error) {
    return toolErrorResponse("storage_analytics", error);
  }
}

// Tool 2: Version management
export const versionManagement: Tool = {
  name: "version_management",
  description:
    "Manage file versions including restore, cleanup, and comparison",
  inputSchema: {
    type: "object",
    properties: {
      itemId: {
        type: "string",
        description: "File item ID",
      },
      itemPath: {
        type: "string",
        description: "Alternative: file path",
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
      action: {
        type: "string",
        enum: ["list", "restore", "delete", "cleanup", "compare"],
        description: "Version management action",
        default: "list",
      },
      versionId: {
        type: "string",
        description: "Version ID for restore/delete/compare actions",
      },
      keepVersions: {
        type: "number",
        description: "Number of versions to keep (for cleanup)",
        default: 5,
      },
      compareVersionId: {
        type: "string",
        description: "Second version ID for comparison",
      },
    },
    required: ["action"],
  },
};

export async function handleVersionManagement(args: AnalyticsToolArgs) {
  try {
    const client = getGraphClient();
    const itemId = optStr(args.itemId);
    const itemPath = optStr(args.itemPath);
    const action = optStr(args.action) ?? "list";
    const versionId = optStr(args.versionId);
    const keepVersions = optNum(args.keepVersions, 5);
    const compareVersionId = optStr(args.compareVersionId);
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

    // Get item ID if path is provided
    let actualItemId = itemId;
    if (!actualItemId && itemPath) {
      const itemEndpoint = `${driveRoot}/root:/${itemPath}`;

      const itemResponse = await client.get<DriveItem>(itemEndpoint);
      if (itemResponse.success && itemResponse.data) {
        actualItemId = itemResponse.data.id;
      } else {
        throw new Error("Failed to resolve item path");
      }
    }

    if (!actualItemId) {
      throw new Error("Either itemId or itemPath is required");
    }

    const baseEndpoint = `${driveRoot}/items/${actualItemId}`;

    switch (action) {
      case "list": {
        const versionsEndpoint = `${baseEndpoint}/versions`;
        const response =
          await client.get<GraphResponse<DriveItemVersion>>(versionsEndpoint);

        if (response.success && response.data) {
          const versions = response.data.value || [];

          // Get current item info
          const currentResponse = await client.get<DriveItem>(baseEndpoint);
          const currentItem = currentResponse.data;

          return jsonTextResponse({
            action: "list",
            file: {
              id: actualItemId,
              name: currentItem?.name,
              currentSize: currentItem?.size,
              webUrl: currentItem?.webUrl,
            },
            versionCount: versions.length,
            totalVersionSize: versions.reduce(
              (sum: number, v: DriveItemVersion) => sum + (v.size || 0),
              0,
            ),
            versions: versions.map((v: DriveItemVersion) => ({
              id: v.id,
              version: v.version,
              size: v.size,
              sizeMB: v.size ? Math.round(v.size / (1024 * 1024)) : 0,
              lastModifiedDateTime: v.lastModifiedDateTime,
              lastModifiedBy: v.lastModifiedBy?.user?.displayName,
              isCurrent: v.id === "current",
            })),
          });
        }
        break;
      }

      case "restore": {
        if (!versionId) {
          throw new Error("versionId is required for restore action");
        }

        const restoreEndpoint = `${baseEndpoint}/versions/${versionId}/restoreVersion`;
        const response = await client.post(restoreEndpoint, {});

        if (response.success) {
          return jsonTextResponse({
            action: "restore",
            success: true,
            message: `Version ${versionId} restored successfully`,
            itemId: actualItemId,
            restoredVersion: versionId,
          });
        }
        break;
      }

      case "delete": {
        if (!versionId) {
          throw new Error("versionId is required for delete action");
        }

        const deleteEndpoint = `${baseEndpoint}/versions/${versionId}`;
        const response = await client.delete(deleteEndpoint);

        if (response.success) {
          return jsonTextResponse({
            action: "delete",
            success: true,
            message: `Version ${versionId} deleted successfully`,
            itemId: actualItemId,
            deletedVersion: versionId,
          });
        }
        break;
      }

      case "cleanup": {
        if (!Number.isInteger(keepVersions) || keepVersions < 1) {
          throw new Error(
            "keepVersions must be an integer greater than or equal to 1",
          );
        }

        const versionsEndpoint = `${baseEndpoint}/versions`;
        const listResponse =
          await client.get<GraphResponse<DriveItemVersion>>(versionsEndpoint);

        if (!listResponse.success || !listResponse.data) {
          throw new Error("Failed to get versions");
        }

        const versions = listResponse.data.value || [];

        // Sort versions by date (newest first)
        versions.sort(
          (a: DriveItemVersion, b: DriveItemVersion) =>
            new Date(b.lastModifiedDateTime).getTime() -
            new Date(a.lastModifiedDateTime).getTime(),
        );

        // Keep only the specified number of versions
        const versionsToDelete = versions.slice(keepVersions);
        const deletedVersions: Array<{
          id: string;
          version?: string;
          size?: number;
          lastModified: string;
        }> = [];
        const failedDeletions: Array<{ id: string; error: string }> = [];

        for (const version of versionsToDelete) {
          if (version.id === "current") continue; // Skip current version

          try {
            const deleteEndpoint = `${baseEndpoint}/versions/${version.id}`;
            await client.delete(deleteEndpoint);
            deletedVersions.push({
              id: version.id,
              version: version.version,
              size: version.size,
              lastModified: version.lastModifiedDateTime,
            });
          } catch (error) {
            failedDeletions.push({
              id: version.id,
              error: createUserFriendlyError(error),
            });
          }
        }

        const spaceSaved = deletedVersions.reduce(
          (sum, v) => sum + (v.size || 0),
          0,
        );

        return jsonTextResponse({
          action: "cleanup",
          success: failedDeletions.length === 0,
          keepVersions,
          originalVersionCount: versions.length,
          deletedCount: deletedVersions.length,
          remainingCount: versions.length - deletedVersions.length,
          spaceSaved,
          spaceSavedMB: Math.round(spaceSaved / (1024 * 1024)),
          deletedVersions,
          failedDeletions,
        });
      }

      case "compare": {
        if (!versionId || !compareVersionId) {
          throw new Error(
            "versionId and compareVersionId are required for compare action",
          );
        }

        // Get both versions
        const [version1Response, version2Response] = await Promise.all([
          client.get<DriveItemVersion>(`${baseEndpoint}/versions/${versionId}`),
          client.get<DriveItemVersion>(
            `${baseEndpoint}/versions/${compareVersionId}`,
          ),
        ]);

        if (
          !version1Response.success ||
          !version1Response.data ||
          !version2Response.success ||
          !version2Response.data
        ) {
          throw new Error("Failed to get versions for comparison");
        }

        const version1 = version1Response.data;
        const version2 = version2Response.data;

        return jsonTextResponse({
          action: "compare",
          itemId: actualItemId,
          comparison: {
            version1: {
              id: version1.id,
              version: version1.version,
              size: version1.size,
              lastModified: version1.lastModifiedDateTime,
              lastModifiedBy: version1.lastModifiedBy?.user?.displayName,
            },
            version2: {
              id: version2.id,
              version: version2.version,
              size: version2.size,
              lastModified: version2.lastModifiedDateTime,
              lastModifiedBy: version2.lastModifiedBy?.user?.displayName,
            },
            differences: {
              sizeDifference: (version2.size || 0) - (version1.size || 0),
              timeDifference:
                new Date(version2.lastModifiedDateTime).getTime() -
                new Date(version1.lastModifiedDateTime).getTime(),
              daysBetween: Math.floor(
                (new Date(version2.lastModifiedDateTime).getTime() -
                  new Date(version1.lastModifiedDateTime).getTime()) /
                  (24 * 60 * 60 * 1000),
              ),
            },
          },
        });
      }

      default:
        throw new Error(`Invalid action: ${action}`);
    }

    throw new Error(`Failed to ${action} versions`);
  } catch (error) {
    return toolErrorResponse("version_management", error);
  }
}

// Export all analytics tools and handlers
export const analyticsTools = [storageAnalytics, versionManagement];

export const analyticsHandlers = {
  storage_analytics: handleStorageAnalytics,
  version_management: handleVersionManagement,
};
