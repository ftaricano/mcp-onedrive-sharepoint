import { redactDiagnostic as redactOutput } from "../utils/redaction.js";
import { parsePositiveInt } from "../utils/parse-number.js";
/**
 * Enhanced error handling for Microsoft Graph API
 * Business-aware error categorization and user-friendly messaging
 */

import { ApiError } from "./models";

const MAX_RETRY_AFTER_HEADER_SECONDS = 300;

export const UNCERTAIN_WRITE_ACTION =
  "The write may have already been applied on the server; verify the remote state before retrying.";

export const UNCERTAIN_WRITE_MESSAGE_SUFFIX =
  "Write outcome is uncertain: the change may have already been applied on the server. Verify the remote state before retrying.";

export type RetryMode = "read" | "write";

export interface GraphApiErrorOptions {
  retryAfterSeconds?: number;
  uncertainWriteOutcome?: boolean;
}

const UNCERTAIN_NETWORK_CODE_RE =
  /^(?:ERR_BAD_RESPONSE|ERR_NETWORK|UND_ERR_.*|ERR_SOCKET_.*|ECONNRESET|ECONNABORTED|ETIMEDOUT|EPIPE|ECONNREFUSED|ENOTFOUND|EAI_AGAIN|EHOSTUNREACH|ENETUNREACH)$/i;

const UNCERTAIN_NETWORK_MSG_RE =
  /timeout of \d+ms exceeded|timed out|socket hang up|stream has been aborted/i;

function parseRetryAfterHeader(headers: unknown): number | undefined {
  if (!headers || typeof headers !== "object") return undefined;
  for (const [key, value] of Object.entries(headers as Record<string, unknown>)) {
    if (key.toLowerCase() !== "retry-after") continue;
    const raw = Array.isArray(value) ? value[0] : value;
    if (typeof raw !== "string" && typeof raw !== "number") return undefined;
    const seconds = parsePositiveInt(raw, 0, MAX_RETRY_AFTER_HEADER_SECONDS);
    return seconds > 0 ? seconds : undefined;
  }
  return undefined;
}

export class GraphApiError extends Error {
  public readonly code: string;
  public readonly statusCode?: number;
  public readonly context?: string;
  public readonly originalError?: unknown;
  public readonly category: ErrorCategory;
  public readonly severity: ErrorSeverity;
  public readonly isRetryable: boolean;
  public readonly suggestedAction?: string;
  public readonly retryAfterSeconds?: number;
  public readonly uncertainWriteOutcome: boolean;

  constructor(
    error: unknown,
    context?: string,
    statusCode?: number,
    options: GraphApiErrorOptions = {},
  ) {
    const axiosLike = GraphApiError.extractAxiosErrorInfo(error);
    // Prefer an explicit statusCode, then whatever an AxiosError carried.
    const effectiveStatus = statusCode ?? axiosLike?.status;
    // Prefer the Graph error payload (has proper code/message) over the
    // generic axios message. This is what Graph returns inside response.data.
    const source = axiosLike?.payload ?? error;
    const existingGraphErr = error instanceof GraphApiError ? error : undefined;

    const uncertainWriteOutcome = Boolean(
      options.uncertainWriteOutcome ?? existingGraphErr?.uncertainWriteOutcome,
    );
    const rawMessage = GraphApiError.extractMessage(source);
    const redactedMessage = redactOutput(rawMessage);
    const finalMessage =
      uncertainWriteOutcome &&
      !redactedMessage.includes("Write outcome is uncertain")
        ? `${redactedMessage} (${UNCERTAIN_WRITE_MESSAGE_SUFFIX})`
        : redactedMessage;
    super(finalMessage);

    this.name = "GraphApiError";
    this.code =
      existingGraphErr?.code ??
      GraphApiError.extractCode(source, axiosLike?.networkCode);
    this.statusCode = effectiveStatus ?? existingGraphErr?.statusCode;
    this.context = context ?? existingGraphErr?.context;
    this.originalError = existingGraphErr?.originalError ?? error;
    const rawRetryAfter =
      options.retryAfterSeconds ??
      axiosLike?.retryAfterSeconds ??
      existingGraphErr?.retryAfterSeconds;
    const clampedRetryAfter =
      rawRetryAfter !== undefined
        ? parsePositiveInt(rawRetryAfter, 0, MAX_RETRY_AFTER_HEADER_SECONDS)
        : 0;
    this.retryAfterSeconds = clampedRetryAfter > 0 ? clampedRetryAfter : undefined;
    this.uncertainWriteOutcome = uncertainWriteOutcome;

    const errorInfo = GraphApiError.categorizeError(this.code, this.statusCode);
    this.category = errorInfo.category;
    this.severity = errorInfo.severity;
    this.isRetryable = uncertainWriteOutcome ? false : errorInfo.isRetryable;
    this.suggestedAction = uncertainWriteOutcome
      ? UNCERTAIN_WRITE_ACTION
      : errorInfo.suggestedAction;
  }

  static withUncertainWriteOutcome(
    error: unknown,
    context?: string,
  ): GraphApiError {
    if (error instanceof GraphApiError && error.uncertainWriteOutcome) {
      return error;
    }
    const base =
      error instanceof GraphApiError
        ? error
        : new GraphApiError(error, context);
    return new GraphApiError(base, base.context ?? context, base.statusCode, {
      retryAfterSeconds: base.retryAfterSeconds,
      uncertainWriteOutcome: true,
    });
  }

  /**
   * Recognize an AxiosError-shaped object without taking a hard dep on axios.
   * Returns the HTTP status (if any), the Graph error payload from
   * `response.data` (if any), any `Retry-After` header value, and the
   * low-level node network code (e.g. `ECONNRESET`) for connection failures
   * where there is no HTTP response.
   */
  private static extractAxiosErrorInfo(
    error: unknown,
  ):
    | {
        status?: number;
        payload?: unknown;
        networkCode?: string;
        retryAfterSeconds?: number;
      }
    | undefined {
    if (!error || typeof error !== "object") return undefined;
    const anyErr = error as {
      isAxiosError?: boolean;
      response?: {
        status?: number;
        data?: unknown;
        headers?: Record<string, unknown>;
      };
      code?: string;
    };
    if (!anyErr.isAxiosError) return undefined;
    return {
      status: anyErr.response?.status,
      payload: anyErr.response?.data,
      networkCode: anyErr.response ? undefined : anyErr.code,
      retryAfterSeconds: parseRetryAfterHeader(anyErr.response?.headers),
    };
  }

  static extractMessage(error: unknown): string {
    if (typeof error === "string") return error;
    if (error && typeof error === "object") {
      const record = error as {
        error?: { message?: unknown };
        message?: unknown;
        error_description?: unknown;
      };
      if (typeof record.error?.message === "string" && record.error.message) {
        return record.error.message;
      }
      if (typeof record.message === "string" && record.message) {
        return record.message;
      }
      if (
        typeof record.error_description === "string" &&
        record.error_description
      ) {
        return record.error_description;
      }
    }
    return "Unknown Microsoft Graph API error";
  }

  static extractCode(error: unknown, fallbackNetworkCode?: string): string {
    if (error && typeof error === "object") {
      const record = error as {
        error?: { code?: unknown } | string;
        code?: unknown;
      };
      if (
        record.error &&
        typeof record.error === "object" &&
        typeof record.error.code === "string"
      ) {
        return record.error.code;
      }
      if (typeof record.code === "string") return record.code;
      if (typeof record.error === "string") return record.error;
    }
    if (fallbackNetworkCode) return fallbackNetworkCode;
    return "UnknownError";
  }

  static categorizeError(code: string, statusCode?: number): ErrorInfo {
    const normalizedCode = code.toLowerCase();

    // Authentication and authorization errors
    if (
      AUTH_ERRORS.some(
        (errorCode) => errorCode.toLowerCase() === normalizedCode,
      ) ||
      statusCode === 401
    ) {
      return {
        category: "Authentication",
        severity: "High",
        isRetryable: false,
        suggestedAction:
          "Verify MICROSOFT_GRAPH_TENANT_ID, MICROSOFT_GRAPH_CLIENT_ID and MICROSOFT_GRAPH_CLIENT_SECRET and the app registration's admin consent",
      };
    }

    // Permission and access errors
    if (
      PERMISSION_ERRORS.some(
        (errorCode) => errorCode.toLowerCase() === normalizedCode,
      ) ||
      statusCode === 403
    ) {
      return {
        category: "Permission",
        severity: "High",
        isRetryable: false,
        suggestedAction:
          "Check that your app has the required permissions and admin consent",
      };
    }

    // Resource not found errors
    if (
      NOT_FOUND_ERRORS.some(
        (errorCode) => errorCode.toLowerCase() === normalizedCode,
      ) ||
      statusCode === 404
    ) {
      return {
        category: "NotFound",
        severity: "Medium",
        isRetryable: false,
        suggestedAction:
          "Verify the resource ID/path is correct and the resource exists",
      };
    }

    // Rate limiting and throttling
    if (
      THROTTLING_ERRORS.some(
        (errorCode) => errorCode.toLowerCase() === normalizedCode,
      ) ||
      statusCode === 429
    ) {
      return {
        category: "Throttling",
        severity: "Medium",
        isRetryable: true,
        suggestedAction:
          "Reduce request frequency and implement exponential backoff",
      };
    }

    // Quota and capacity errors
    if (
      QUOTA_ERRORS.some(
        (errorCode) => errorCode.toLowerCase() === normalizedCode,
      ) ||
      statusCode === 507
    ) {
      return {
        category: "Quota",
        severity: "High",
        isRetryable: false,
        suggestedAction:
          "Free up storage space or upgrade your Office 365 plan",
      };
    }

    // Validation and input errors
    if (
      VALIDATION_ERRORS.some(
        (errorCode) => errorCode.toLowerCase() === normalizedCode,
      ) ||
      statusCode === 400
    ) {
      return {
        category: "Validation",
        severity: "Medium",
        isRetryable: false,
        suggestedAction: "Check input parameters and request format",
      };
    }

    // Conflict errors (optimistic concurrency, etc.)
    if (
      CONFLICT_ERRORS.some(
        (errorCode) => errorCode.toLowerCase() === normalizedCode,
      ) ||
      statusCode === 409
    ) {
      return {
        category: "Conflict",
        severity: "Medium",
        isRetryable: true,
        suggestedAction:
          "Resource was modified by another process. Refresh and retry",
      };
    }

    // Server and service errors
    if (
      SERVER_ERRORS.some(
        (errorCode) => errorCode.toLowerCase() === normalizedCode,
      ) ||
      (statusCode && statusCode >= 500)
    ) {
      return {
        category: "Server",
        severity: "High",
        isRetryable: true,
        suggestedAction:
          "Microsoft Graph service may be experiencing issues. Try again later",
      };
    }

    // Network and connectivity errors
    if (
      NETWORK_ERRORS.some(
        (errorCode) => errorCode.toLowerCase() === normalizedCode,
      )
    ) {
      return {
        category: "Network",
        severity: "Medium",
        isRetryable: true,
        suggestedAction: "Check internet connectivity and try again",
      };
    }

    // Default case
    return {
      category: "Unknown",
      severity: "Medium",
      isRetryable: false,
      suggestedAction:
        "Review the error details and contact support if the issue persists",
    };
  }

  toApiError(): ApiError {
    return {
      code: this.code,
      message: this.message,
      details: this.suggestedAction,
      statusCode: this.statusCode,
      context: this.context,
    };
  }

  toString(): string {
    let errorStr = `${this.category} Error [${this.code}]: ${this.message}`;

    if (this.context) {
      errorStr += `\nContext: ${this.context}`;
    }

    if (this.statusCode) {
      errorStr += `\nHTTP Status: ${this.statusCode}`;
    }

    if (this.suggestedAction) {
      errorStr += `\nSuggested Action: ${this.suggestedAction}`;
    }

    return errorStr;
  }
}

// Error categorization types
type ErrorCategory =
  | "Authentication"
  | "Permission"
  | "NotFound"
  | "Throttling"
  | "Quota"
  | "Validation"
  | "Conflict"
  | "Server"
  | "Network"
  | "Unknown";

type ErrorSeverity = "Low" | "Medium" | "High" | "Critical";

interface ErrorInfo {
  category: ErrorCategory;
  severity: ErrorSeverity;
  isRetryable: boolean;
  suggestedAction: string;
}

// Error code classifications
const AUTH_ERRORS = [
  "InvalidAuthenticationToken",
  "AuthenticationFailure",
  "ExpiredAuthenticationToken",
  "MalformedAuthenticationToken",
  "InvalidTokenType",
  "TokenNotFound",
  "Unauthenticated",
];

const PERMISSION_ERRORS = [
  "Forbidden",
  "InsufficientScope",
  "AccessDenied",
  "Unauthorized",
  "InsufficientPrivileges",
  "InvalidPermission",
  "ConsentRequired",
  "UserNotInTenant",
];

const NOT_FOUND_ERRORS = [
  "NotFound",
  "ResourceNotFound",
  "ItemNotFound",
  "FileNotFound",
  "DriveItemNotFound",
  "SiteNotFound",
  "ListNotFound",
  "WorkbookNotFound",
  "WorksheetNotFound",
];

const THROTTLING_ERRORS = [
  "TooManyRequests",
  "RateLimitExceeded",
  "RequestThrottled",
  "ThrottledRequest",
  "ServiceUnavailable",
  "TemporarilyUnavailable",
];

const QUOTA_ERRORS = [
  "InsufficientStorage",
  "QuotaExceeded",
  "StorageQuotaExceeded",
  "DiskQuotaExceeded",
  "FileSizeLimitExceeded",
  "ItemCountLimitExceeded",
];

const VALIDATION_ERRORS = [
  "BadRequest",
  "InvalidRequest",
  "InvalidParameter",
  "MalformedRequest",
  "InvalidRange",
  "InvalidFilter",
  "InvalidOrderBy",
  "ValidationError",
  "InvalidFileName",
  "InvalidPath",
  "UnsupportedMediaType",
];

const CONFLICT_ERRORS = [
  "Conflict",
  "ResourceModified",
  "ConcurrencyFailure",
  "NameAlreadyExists",
  "ItemAlreadyExists",
  "DuplicateName",
  "VersionConflict",
];

const SERVER_ERRORS = [
  "InternalServerError",
  "ServiceUnavailable",
  "BadGateway",
  "GatewayTimeout",
  "ServiceError",
  "TemporaryFailure",
  "UnexpectedError",
];

const NETWORK_ERRORS = [
  "NetworkError",
  "ConnectionError",
  "TimeoutError",
  "DNSError",
  "ConnectionRefused",
  "ConnectionTimeout",
  // Node network errors propagated by axios when there is no HTTP response.
  "ECONNRESET",
  "ECONNREFUSED",
  "ECONNABORTED",
  "ETIMEDOUT",
  "EAI_AGAIN",
  "ENOTFOUND",
  "EHOSTUNREACH",
  "ENETUNREACH",
  "EPIPE",
];

export function isUncertainServerOutcome(error: GraphApiError): boolean {
  if (error.uncertainWriteOutcome) return true;
  // HTTP 408 (Request Timeout) and HTTP 5xx (except 507 InsufficientStorage)
  // do not guarantee a mutating request was rejected before server execution.
  if (
    error.statusCode === 408 ||
    (error.statusCode !== undefined &&
      error.statusCode >= 500 &&
      error.statusCode <= 599 &&
      error.statusCode !== 507)
  ) {
    return true;
  }
  // Aborted/truncated mid-body response (axios 1.22.0 returns ERR_BAD_RESPONSE
  // with response.status = 200 after the stream is aborted on timeout).
  if (error.code === "ERR_BAD_RESPONSE") {
    return true;
  }
  // Any network/timeout failure, Graph server error without HTTP status (e.g.
  // top-level error payload inside 2xx), or Axios transport error with no HTTP response.
  if (error.statusCode === undefined) {
    const normalizedCode = error.code.toLowerCase();
    if (error.category === "Network" || error.category === "Server") return true;
    if (
      normalizedCode === "temporarilyunavailable" ||
      SERVER_ERRORS.some((c) => c.toLowerCase() === normalizedCode)
    ) {
      return true;
    }
    if (UNCERTAIN_NETWORK_CODE_RE.test(error.code)) return true;
    if (UNCERTAIN_NETWORK_MSG_RE.test(error.message)) return true;
    const orig = error.originalError as
      | { isAxiosError?: boolean; response?: unknown }
      | undefined;
    if (orig && typeof orig === "object" && orig.isAxiosError && !orig.response) {
      return true;
    }
  }
  return false;
}

// Retry logic helper
export class RetryHelper {
  static shouldRetry(
    error: GraphApiError,
    attempt: number,
    maxAttempts: number = 3,
    mode: RetryMode = "read",
  ): boolean {
    if (attempt >= maxAttempts) return false;
    if (error.uncertainWriteOutcome) return false;

    if (mode === "write") {
      // Fail-closed for mutating operations: only HTTP 429 proves pre-execution
      // throttling rejection. Network/timeout errors and 5xx cannot rule out
      // server-side side effects and must not be retried automatically.
      return error.statusCode === 429;
    }

    if (!error.isRetryable) return false;

    // Don't retry authentication or permission errors
    if (
      error.category === "Authentication" ||
      error.category === "Permission"
    ) {
      return false;
    }

    return true;
  }

  static getRetryDelay(
    attempt: number,
    baseDelay: number = 1000,
    retryAfterSeconds?: number,
  ): number {
    // Exponential backoff with jitter
    const exponentialDelay = baseDelay * Math.pow(2, attempt - 1);
    const jitter = Math.random() * 0.1 * exponentialDelay;
    const backoffDelay = exponentialDelay + jitter;
    if (retryAfterSeconds !== undefined && retryAfterSeconds > 0) {
      const clampedSeconds = parsePositiveInt(
        retryAfterSeconds,
        0,
        MAX_RETRY_AFTER_HEADER_SECONDS,
      );
      if (clampedSeconds > 0) {
        return Math.max(backoffDelay, clampedSeconds * 1000);
      }
    }
    return backoffDelay;
  }

  static async withRetry<T>(
    operation: () => Promise<T>,
    context: string,
    maxAttempts: number = 3,
    baseDelay: number = 1000,
    mode: RetryMode = "read",
  ): Promise<T> {
    let lastError: GraphApiError;

    for (let attempt = 1; attempt <= maxAttempts; attempt++) {
      try {
        return await operation();
      } catch (error) {
        const graphError =
          error instanceof GraphApiError
            ? error
            : new GraphApiError(error, context);

        lastError = graphError;

        if (!this.shouldRetry(graphError, attempt, maxAttempts, mode)) {
          if (mode === "write" && isUncertainServerOutcome(graphError)) {
            throw GraphApiError.withUncertainWriteOutcome(graphError, context);
          }
          throw graphError;
        }

        if (attempt < maxAttempts) {
          const delay = this.getRetryDelay(
            attempt,
            baseDelay,
            graphError.retryAfterSeconds,
          );
          console.log(
            `Retrying ${context} in ${delay}ms (attempt ${attempt}/${maxAttempts})`,
          );
          await new Promise((resolve) => setTimeout(resolve, delay));
        }
      }
    }

    throw lastError!;
  }
}

// Utility functions for common error scenarios
export function isAuthenticationError(error: unknown): boolean {
  const graphError =
    error instanceof GraphApiError ? error : new GraphApiError(error);
  return graphError.category === "Authentication";
}

export function isPermissionError(error: unknown): boolean {
  const graphError =
    error instanceof GraphApiError ? error : new GraphApiError(error);
  return graphError.category === "Permission";
}

export function isNotFoundError(error: unknown): boolean {
  const graphError =
    error instanceof GraphApiError ? error : new GraphApiError(error);
  return graphError.category === "NotFound";
}

export function isThrottlingError(error: unknown): boolean {
  const graphError =
    error instanceof GraphApiError ? error : new GraphApiError(error);
  return graphError.category === "Throttling";
}

export function createUserFriendlyError(
  error: unknown,
  context?: string,
): string {
  const graphError =
    error instanceof GraphApiError ? error : new GraphApiError(error, context);

  let message = `${graphError.category} Error: ${graphError.message}`;

  if (graphError.suggestedAction) {
    message += `\n\nSuggested Action: ${graphError.suggestedAction}`;
  }

  return redactOutput(message);
}
