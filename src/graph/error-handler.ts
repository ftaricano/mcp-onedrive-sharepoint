import { redactDiagnostic as redactOutput } from "../utils/redaction.js";
/**
 * Enhanced error handling for Microsoft Graph API
 * Business-aware error categorization and user-friendly messaging
 */

import { ApiError } from "./models";

export class GraphApiError extends Error {
  public readonly code: string;
  public readonly statusCode?: number;
  public readonly context?: string;
  public readonly originalError?: unknown;
  public readonly category: ErrorCategory;
  public readonly severity: ErrorSeverity;
  public readonly isRetryable: boolean;
  public readonly suggestedAction?: string;

  constructor(
    error: unknown,
    context?: string,
    statusCode?: number,
  ) {
    const axiosLike = GraphApiError.extractAxiosErrorInfo(error);
    // Prefer an explicit statusCode, then whatever an AxiosError carried.
    const effectiveStatus = statusCode ?? axiosLike?.status;
    // Prefer the Graph error payload (has proper code/message) over the
    // generic axios message. This is what Graph returns inside response.data.
    const source = axiosLike?.payload ?? error;

    const message = GraphApiError.extractMessage(source);
    super(redactOutput(message));

    this.name = "GraphApiError";
    this.code = GraphApiError.extractCode(source, axiosLike?.networkCode);
    this.statusCode = effectiveStatus;
    this.context = context;
    this.originalError = error;

    const errorInfo = GraphApiError.categorizeError(this.code, effectiveStatus);
    this.category = errorInfo.category;
    this.severity = errorInfo.severity;
    this.isRetryable = errorInfo.isRetryable;
    this.suggestedAction = errorInfo.suggestedAction;
  }

  /**
   * Recognize an AxiosError-shaped object without taking a hard dep on axios.
   * Returns the HTTP status (if any), the Graph error payload from
   * `response.data` (if any), and the low-level node network code (e.g.
   * `ECONNRESET`) for connection failures where there is no HTTP response.
   */
  private static extractAxiosErrorInfo(
    error: unknown,
  ): { status?: number; payload?: unknown; networkCode?: string } | undefined {
    if (!error || typeof error !== "object") return undefined;
    const anyErr = error as {
      isAxiosError?: boolean;
      response?: { status?: number; data?: unknown };
      code?: string;
    };
    if (!anyErr.isAxiosError) return undefined;
    return {
      status: anyErr.response?.status,
      payload: anyErr.response?.data,
      networkCode: anyErr.response ? undefined : anyErr.code,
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

// Retry logic helper
export class RetryHelper {
  static shouldRetry(
    error: GraphApiError,
    attempt: number,
    maxAttempts: number = 3,
  ): boolean {
    if (attempt >= maxAttempts) return false;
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

  static getRetryDelay(attempt: number, baseDelay: number = 1000): number {
    // Exponential backoff with jitter
    const exponentialDelay = baseDelay * Math.pow(2, attempt - 1);
    const jitter = Math.random() * 0.1 * exponentialDelay;
    return exponentialDelay + jitter;
  }

  static async withRetry<T>(
    operation: () => Promise<T>,
    context: string,
    maxAttempts: number = 3,
    baseDelay: number = 1000,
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

        if (!this.shouldRetry(graphError, attempt, maxAttempts)) {
          throw graphError;
        }

        if (attempt < maxAttempts) {
          const delay = this.getRetryDelay(attempt, baseDelay);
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
