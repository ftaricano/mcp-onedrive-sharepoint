/**
 * SHA-256 integrity helpers for file download and read-after-write upload verification.
 */

import { createHash } from "node:crypto";
import { type ReadStream } from "node:fs";
import { open, stat, writeFile } from "node:fs/promises";
import { type getGraphClient } from "../../graph/client.js";
import { GraphApiError } from "../../graph/error-handler.js";
import { type DriveItem } from "../../graph/models.js";
import { buildDriveItemEndpoint } from "../../graph/resource-resolver.js";
import { metadataCache } from "../../utils/cache-manager.js";

const UNSAFE_ITEM_ID_RE = /[/?#%\\\s\u0000-\u001f\u007f]|\.\./;
const VERIFY_SELECT_PARAMS = { $select: "id,name,size,eTag,cTag,file" } as const;

export interface LocalFileIntegrity {
  sha256: string;
  size: number;
}

export interface UploadVerificationResult {
  verified: true;
  method: "read-after-write";
  sizeMatch: true;
  eTagMatch: boolean | null;
  cTagMatch: boolean | null;
  remoteSha256Match: boolean | null;
  remote: {
    id: string;
    size: number;
    eTag: string | null;
    cTag: string | null;
  };
}

export interface VerifyUploadedItemParams {
  item: DriveItem;
  localSha256: string;
  localSize: number;
  siteId?: string;
  driveId?: string;
}

function invalidRequestError(message: string, context: string): GraphApiError {
  return new GraphApiError(
    { error: { code: "InvalidRequest", message } },
    context,
    400,
  );
}

function integrityFailureError(
  message: string,
  context: string,
): GraphApiError {
  return new GraphApiError(
    { error: { code: "ValidationError", message } },
    context,
  );
}

export function isSafeDriveItemId(id: unknown): id is string {
  return (
    typeof id === "string" &&
    id.length > 0 &&
    id !== "." &&
    !UNSAFE_ITEM_ID_RE.test(id)
  );
}

export function parseUploadVerify(value: unknown): boolean {
  if (value === undefined) {
    return false;
  }
  if (typeof value !== "boolean") {
    throw invalidRequestError(
      'Invalid "verify": expected a boolean.',
      "upload_file",
    );
  }
  return value;
}

export function computeBufferSha256(buffer: Buffer): string {
  return createHash("sha256").update(buffer).digest("hex");
}

export async function hashLocalFileSha256(
  filePath: string,
): Promise<LocalFileIntegrity> {
  const preStats = await stat(filePath);
  if (!preStats.isFile()) {
    throw invalidRequestError(
      "Local path must reference a regular file.",
      "file_integrity",
    );
  }

  const handle = await open(filePath, "r");
  let stream: ReadStream | undefined;
  try {
    const fdStats = await handle.stat();
    if (!fdStats.isFile()) {
      throw invalidRequestError(
        "Local path must reference a regular file.",
        "file_integrity",
      );
    }

    const hash = createHash("sha256");
    let bytesRead = 0;

    await new Promise<void>((resolve, reject) => {
      stream = handle.createReadStream({ autoClose: false });
      stream.on("data", (chunk: string | Buffer) => {
        const buf = Buffer.isBuffer(chunk) ? chunk : Buffer.from(chunk);
        bytesRead += buf.length;
        hash.update(buf);
      });
      stream.on("error", reject);
      stream.on("end", resolve);
    });

    if (bytesRead !== fdStats.size) {
      throw integrityFailureError(
        `Local file size changed while computing SHA-256: stat=${fdStats.size}, read=${bytesRead}.`,
        "file_integrity",
      );
    }

    return {
      sha256: hash.digest("hex"),
      size: bytesRead,
    };
  } finally {
    if (stream && !stream.destroyed) {
      stream.destroy();
    }
    await handle.close().catch(() => {});
  }
}

export async function verifyWrittenFileIntegrity(
  filePath: string,
  expectedSha256: string,
  expectedSize: number,
): Promise<LocalFileIntegrity> {
  const written = await hashLocalFileSha256(filePath);
  if (written.size !== expectedSize) {
    throw integrityFailureError(
      `Downloaded file verification failed (size): expected ${expectedSize} bytes, wrote ${written.size} bytes.`,
      "download_file",
    );
  }
  if (written.sha256 !== expectedSha256.toLowerCase()) {
    throw integrityFailureError(
      "Downloaded file verification failed (sha256): written bytes do not match downloaded SHA-256.",
      "download_file",
    );
  }
  return written;
}

export async function writeAndVerifyDownloadedFile(
  filePath: string,
  buffer: Buffer,
): Promise<LocalFileIntegrity> {
  const expectedSha256 = computeBufferSha256(buffer);
  await writeFile(filePath, buffer);
  return verifyWrittenFileIntegrity(filePath, expectedSha256, buffer.length);
}

export async function verifyUploadedItem(
  client: ReturnType<typeof getGraphClient>,
  params: VerifyUploadedItemParams,
): Promise<UploadVerificationResult> {
  const { item, localSha256, localSize, siteId, driveId } = params;

  if (!isSafeDriveItemId(item.id)) {
    throw integrityFailureError(
      "Upload verification failed: uploaded item id is missing or unsafe.",
      "upload_file",
    );
  }

  const endpoint = buildDriveItemEndpoint({
    itemId: item.id,
    siteId,
    driveId,
  });
  const selectParams = { ...VERIFY_SELECT_PARAMS };
  // Ensure read-after-write always fetches fresh remote state from Graph.
  metadataCache.delete(`${endpoint}:${JSON.stringify(selectParams)}`);

  const response = await client.get<DriveItem>(endpoint, selectParams);
  if (!response.success || !response.data) {
    throw integrityFailureError(
      "Upload verification failed: read-after-write metadata request returned no item data.",
      "upload_file",
    );
  }

  const remote = response.data;
  if (typeof remote.id !== "string" || remote.id !== item.id) {
    throw integrityFailureError(
      "Upload verification failed (id): remote item id is missing or does not match uploaded item id.",
      "upload_file",
    );
  }

  if (
    typeof remote.size !== "number" ||
    !Number.isFinite(remote.size) ||
    remote.size !== localSize
  ) {
    throw integrityFailureError(
      `Upload verification failed (size): remote size (${remote.size ?? "missing"}) does not match local file size (${localSize}).`,
      "upload_file",
    );
  }

  if (item.size != null && remote.size !== item.size) {
    throw integrityFailureError(
      `Upload verification failed (size): remote size (${remote.size}) does not match upload response size (${item.size}).`,
      "upload_file",
    );
  }

  const verifyVersionTag = (
    tagName: "eTag" | "cTag",
    uploadedTag: unknown,
    remoteTag: unknown,
  ): { match: boolean | null; remoteValue: string | null } => {
    if (
      remoteTag !== undefined &&
      remoteTag !== null &&
      typeof remoteTag !== "string"
    ) {
      throw integrityFailureError(
        `Upload verification failed (${tagName}): remote ${tagName} must be a string.`,
        "upload_file",
      );
    }

    const hasUploadedTag =
      typeof uploadedTag === "string" && uploadedTag.length > 0;
    const normalizedRemoteTag =
      typeof remoteTag === "string" && remoteTag.length > 0 ? remoteTag : null;

    if (hasUploadedTag) {
      if (normalizedRemoteTag === null) {
        throw integrityFailureError(
          `Upload verification failed (${tagName}): remote ${tagName} is missing or empty.`,
          "upload_file",
        );
      }
      if (normalizedRemoteTag !== uploadedTag) {
        throw integrityFailureError(
          `Upload verification failed (${tagName}): remote ${tagName} does not match uploaded item ${tagName}.`,
          "upload_file",
        );
      }
      return { match: true, remoteValue: normalizedRemoteTag };
    }

    return { match: null, remoteValue: normalizedRemoteTag };
  };

  const eTagResult = verifyVersionTag("eTag", item.eTag, remote.eTag);
  const cTagResult = verifyVersionTag("cTag", item.cTag, remote.cTag);
  const eTagMatch = eTagResult.match;
  const cTagMatch = cTagResult.match;

  const rawRemoteSha256: unknown = remote.file?.hashes?.sha256Hash;
  let remoteSha256Match: boolean | null = null;
  if (
    rawRemoteSha256 !== undefined &&
    rawRemoteSha256 !== null &&
    rawRemoteSha256 !== ""
  ) {
    if (
      typeof rawRemoteSha256 !== "string" ||
      rawRemoteSha256.trim().toLowerCase() !== localSha256.toLowerCase()
    ) {
      throw integrityFailureError(
        "Upload verification failed (sha256Hash): remote sha256Hash does not match local file SHA-256.",
        "upload_file",
      );
    }
    remoteSha256Match = true;
  }

  return {
    verified: true,
    method: "read-after-write",
    sizeMatch: true,
    eTagMatch,
    cTagMatch,
    remoteSha256Match,
    remote: {
      id: remote.id,
      size: remote.size,
      eTag: eTagResult.remoteValue,
      cTag: cTagResult.remoteValue,
    },
  };
}
