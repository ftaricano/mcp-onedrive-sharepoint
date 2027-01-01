import {
  GraphApiError,
  UNCERTAIN_WRITE_ACTION,
  isAuthenticationError,
  isNotFoundError,
  isPermissionError,
  isThrottlingError,
} from "../graph/error-handler.js";
import { MAX_RETRY_AFTER_SECONDS } from "../graph/client.js";
import { parsePositiveInt } from "../utils/parse-number.js";
import { redactDiagnostic, redactOutput } from "../utils/redaction.js";
import { extractText } from "./args.js";

export type CliErrorCode =
  | "INVALID_ARGS" | "UNKNOWN_TOOL" | "PATH_OUTSIDE_ROOT"
  | "AUTH_ERROR" | "PERMISSION_DENIED" | "NOT_FOUND"
  | "RATE_LIMITED" | "TRANSIENT_ERROR" | "TOOL_ERROR" | "INTERNAL_ERROR";

export interface CliErrorEnvelope {
  ok: false;
  error: {
    code: CliErrorCode;
    message: string;
    retryable: boolean;
    statusCode?: number;
    retryAfterSeconds?: number;
    hint?: string;
    tool?: string;
  };
}

export interface ClassifiedCliError {
  envelope: CliErrorEnvelope;
  exitCode: number;
}

export const CLI_EXIT_CODES = Object.freeze({
  SUCCESS: 0,
  INTERNAL_ERROR: 1,
  INVALID_ARGS: 2,
  UNKNOWN_TOOL: 2,
  PATH_OUTSIDE_ROOT: 2,
  TOOL_ERROR: 2,
  AUTH_ERROR: 3,
  PERMISSION_DENIED: 3,
  NOT_FOUND: 4,
  RATE_LIMITED: 5,
  TRANSIENT_ERROR: 5,
} as const);

const ALLOWED_CODES = new Set(Object.keys(CLI_EXIT_CODES).filter((k) => k !== "SUCCESS"));
const PATH_OUTSIDE_ROOT_RE = /\bMCP_LOCAL_FILE_ROOT\b|symlink escape|outside.*local.*root/i;
const AUTH_CODE_RE =
  /^(?:AADSTS\d+|invalid_client|invalid_grant|unauthorized_client|invalid_scope|no_tokens_found|endpoints_resolution_error|authority_uri_insecure|invalid_authority|client_credentials|auth_error|InvalidAuthenticationToken|AuthenticationFailure|ExpiredAuthenticationToken|MalformedAuthenticationToken|InvalidTokenType|TokenNotFound|Unauthenticated)$/i;
const AUTH_MSG_RE =
  /\b(?:AADSTS\d+|invalid_client|invalid_grant|unauthorized_client|InvalidAuthenticationToken|AuthenticationFailure|ExpiredAuthenticationToken|MalformedAuthenticationToken|Unauthenticated)\b|\b(?:HTTP|status(?:\s+code)?)\s*[:=]?\s*401\b|Missing MICROSOFT_GRAPH_CLIENT_ID|Missing Microsoft Graph client secret|MICROSOFT_GRAPH_CLIENT_SECRET|Delegated device-code authentication is disabled|ods auth is disabled|Authentication not initialized|Client credentials flow returned no token|Missing required scopes|At least one Microsoft Graph scope is required/i;
const PERM_MSG_RE =
  /\b(?:AccessDenied|InsufficientScope|InsufficientPrivileges|Authorization_RequestDenied|ErrorAccessDenied|ConsentRequired|Forbidden)\b|\b(?:HTTP|status(?:\s+code)?)\s*[:=]?\s*403\b/i;
const NOT_FOUND_MSG_RE =
  /\b(?:ItemNotFound|ResourceNotFound|FileNotFound|DriveItemNotFound|SiteNotFound|ListNotFound|ErrorItemNotFound|Request_ResourceNotFound|NotFound)\b|\b(?:HTTP|status(?:\s+code)?)\s*[:=]?\s*404\b/i;
const RATE_CODE_RE = /^(?:TooManyRequests|RateLimitExceeded|RequestThrottled|ThrottledRequest|activityLimitReached)$/i;
const RATE_MSG_RE =
  /\b(?:TooManyRequests|RateLimitExceeded|RequestThrottled|ThrottledRequest|activityLimitReached)\b|\b(?:HTTP|status(?:\s+code)?)\s*[:=]?\s*429\b/i;
const TRANSIENT_CODE_RE =
  /^(?:ECONNRESET|ETIMEDOUT|ENOTFOUND|EAI_AGAIN|ECONNREFUSED|ECONNABORTED|EHOSTUNREACH|ENETUNREACH|EPIPE|UND_ERR_CONNECT_TIMEOUT|UND_ERR_HEADERS_TIMEOUT|UND_ERR_BODY_TIMEOUT|UND_ERR_SOCKET|TimeoutError|NetworkError|ConnectionError|ConnectionTimeout|ConnectionRefused|DNSError|ServiceUnavailable|TemporarilyUnavailable|BadGateway|GatewayTimeout|InternalServerError|ServiceError|TemporaryFailure)$/i;
const TRANSIENT_MSG_RE =
  /\b(?:ECONNRESET|ETIMEDOUT|ENOTFOUND|EAI_AGAIN|ECONNREFUSED|ECONNABORTED|EHOSTUNREACH|ENETUNREACH|EPIPE|ServiceUnavailable|TemporarilyUnavailable|BadGateway|GatewayTimeout|InternalServerError|TemporaryFailure|socket hang up)\b|\b(?:HTTP|status(?:\s+code)?)\s*[:=]?\s*5(?!07)\d{2}\b|timed out|timeout of \d+ms exceeded/i;
const RETRY_AFTER_TEXT_RE = /retry[- ]after[:=\s]+(\d+)/i;
const GENERIC_GRAPH_HINT = "Review the error details and contact support if the issue persists";
const MSAL_ERR_NAME_RE =
  /^(?:AuthError|ClientAuthError|ClientConfigurationError|InteractionRequiredAuthError)$/i;
const UNCERTAIN_WRITE_MSG_RE =
  /write outcome is uncertain|may have (?:already )?been applied on the server/i;

const DEFAULT_HINTS: Partial<Record<CliErrorCode, string>> = {
  PATH_OUTSIDE_ROOT: "Set MCP_LOCAL_FILE_ROOT to an allowed base directory or move the file inside the current allowed root.",
  AUTH_ERROR: "Verify MICROSOFT_GRAPH_TENANT_ID, MICROSOFT_GRAPH_CLIENT_ID, and MICROSOFT_GRAPH_CLIENT_SECRET in the environment.",
  PERMISSION_DENIED: "Verify the app registration has the required Microsoft Graph application permissions and admin consent.",
  NOT_FOUND: "Verify the site, drive, item ID, or remote path exists and is spelled correctly.",
  RATE_LIMITED: "Wait before retrying (respect retryAfterSeconds when present) and reduce request concurrency.",
  TRANSIENT_ERROR: "Transient upstream or network failure. Retry the command with backoff.",
  UNKNOWN_TOOL: 'Run "ods list" to see available tools.',
};

interface ExtractedSignals {
  message: string;
  code?: string;
  category?: string;
  statusCode?: number;
  retryAfterSeconds?: number;
  hint?: string;
  isMsalError?: boolean;
  isGraphError?: boolean;
  uncertainWriteOutcome?: boolean;
}

const firstStr = (...vals: unknown[]): string | undefined =>
  vals.find((v): v is string => typeof v === "string" && v.length > 0);
const asObj = (v: unknown): Record<string, unknown> | undefined =>
  v && typeof v === "object" && !Array.isArray(v) ? (v as Record<string, unknown>) : undefined;
const normalizeCode = (code: string): CliErrorCode =>
  ALLOWED_CODES.has(code) ? (code as CliErrorCode) : "INTERNAL_ERROR";
export const exitCodeForError = (code: CliErrorCode): number => CLI_EXIT_CODES[normalizeCode(code)];
const asHttpStatus = (v: unknown): number | undefined =>
  typeof v === "number" && Number.isInteger(v) && v >= 100 && v <= 599 ? v : undefined;
const normalizeHint = (v: unknown): string | undefined => {
  const s = typeof v === "string" ? v.trim() : "";
  return s && s !== GENERIC_GRAPH_HINT ? s : undefined;
};
const parseRetryAfter = (v: unknown): number | undefined => {
  if (typeof v !== "string" && typeof v !== "number") return undefined;
  const parsed = parsePositiveInt(v, 0, MAX_RETRY_AFTER_SECONDS);
  return parsed > 0 ? parsed : undefined;
};

function readHeaderRetryAfter(headers: unknown): number | undefined {
  const rec = asObj(headers);
  if (!rec) return undefined;
  for (const [k, v] of Object.entries(rec)) {
    if (k.toLowerCase() === "retry-after") return parseRetryAfter(Array.isArray(v) ? v[0] : v);
  }
  return undefined;
}

function extractRetryAfter(
  error: unknown,
  message: string,
  visited = new WeakSet<object>(),
): number | undefined {
  const obj = asObj(error);
  if (obj && !visited.has(obj)) {
    visited.add(obj);
    const found =
      parseRetryAfter(obj.retryAfterSeconds) ??
      parseRetryAfter(obj.retryAfter) ??
      readHeaderRetryAfter(obj.headers) ??
      readHeaderRetryAfter(asObj(obj.response)?.headers) ??
      (obj.originalError
        ? extractRetryAfter(obj.originalError, "", visited)
        : undefined);
    if (found !== undefined) return found;
  }
  const match = RETRY_AFTER_TEXT_RE.exec(message);
  return match ? parseRetryAfter(match[1]) : undefined;
}

function sanitizeEnvelope(envelope: CliErrorEnvelope): CliErrorEnvelope {
  const code = normalizeCode(envelope.error.code);
  const rest: Omit<CliErrorEnvelope["error"], "code"> = {
    message: redactDiagnostic(envelope.error.message || "Command failed"),
    retryable: Boolean(envelope.error.retryable),
  };
  const statusCode = asHttpStatus(envelope.error.statusCode);
  if (statusCode !== undefined) rest.statusCode = statusCode;
  const retryAfter = parseRetryAfter(envelope.error.retryAfterSeconds);
  if (retryAfter !== undefined) rest.retryAfterSeconds = retryAfter;
  if (typeof envelope.error.hint === "string" && envelope.error.hint.trim()) {
    rest.hint = redactDiagnostic(envelope.error.hint);
  }
  if (typeof envelope.error.tool === "string" && envelope.error.tool.trim()) {
    rest.tool = redactDiagnostic(envelope.error.tool);
  }
  // Pass all non-enum fields through redactOutput while keeping the allowlisted
  // CliErrorCode intact (src/utils/redaction.ts masks unknown "code" keys).
  const redactedRest = JSON.parse(redactOutput(JSON.stringify(rest), false)) as Omit<
    CliErrorEnvelope["error"],
    "code"
  >;
  return { ok: false, error: { code, ...redactedRest } };
}

export function createCliError(options: {
  code: CliErrorCode;
  message: string;
  retryable?: boolean;
  statusCode?: number;
  retryAfterSeconds?: number;
  hint?: string;
  tool?: string;
}): ClassifiedCliError {
  const code = normalizeCode(options.code);
  const envelope = sanitizeEnvelope({
    ok: false,
    error: {
      code,
      message: options.message,
      retryable: options.retryable ?? (code === "RATE_LIMITED" || code === "TRANSIENT_ERROR"),
      statusCode: options.statusCode,
      retryAfterSeconds: options.retryAfterSeconds,
      hint: options.hint ?? DEFAULT_HINTS[code],
      tool: options.tool,
    },
  });
  return { envelope, exitCode: exitCodeForError(envelope.error.code) };
}

export const serializeCliErrorEnvelope = (envelope: CliErrorEnvelope): string =>
  JSON.stringify(sanitizeEnvelope(envelope), null, 2);

export function formatCliStderrLine(envelope: CliErrorEnvelope): string {
  const sanitized = sanitizeEnvelope(envelope);
  const singleLine = redactDiagnostic(sanitized.error.message).replace(/\s*\r?\n\s*/g, " ").trim();
  return `Error [${sanitized.error.code}]: ${singleLine}\n`;
}

function classifyFromSignals(
  signals: ExtractedSignals,
  sourceError: unknown,
  fallbackCode: "TOOL_ERROR" | "INTERNAL_ERROR",
  tool?: string,
): ClassifiedCliError {
  const { message, statusCode, retryAfterSeconds, category } = signals;
  const rawCode = signals.code ?? "";
  const isTransient5xx =
    statusCode !== undefined &&
    statusCode >= 500 &&
    statusCode <= 599 &&
    statusCode !== 507;

  let code: CliErrorCode;
  if (PATH_OUTSIDE_ROOT_RE.test(message)) {
    code = "PATH_OUTSIDE_ROOT";
  } else if (signals.uncertainWriteOutcome) {
    // Never classify an uncertain write as TRANSIENT_ERROR (exit 5), which
    // invites blind automatic retries and risks duplicate server-side writes.
    code = "INTERNAL_ERROR";
  } else if (statusCode === 429) {
    code = "RATE_LIMITED";
  } else if (statusCode === 401) {
    code = "AUTH_ERROR";
  } else if (statusCode === 403) {
    code = "PERMISSION_DENIED";
  } else if (statusCode === 404) {
    code = "NOT_FOUND";
  } else if (statusCode === 507) {
    code = "TOOL_ERROR";
  } else if (isTransient5xx) {
    code = "TRANSIENT_ERROR";
  } else if (
    RATE_CODE_RE.test(rawCode) ||
    (!TRANSIENT_CODE_RE.test(rawCode) &&
      (category === "Throttling" || (sourceError !== undefined && isThrottlingError(sourceError)))) ||
    RATE_MSG_RE.test(message)
  ) {
    code = "RATE_LIMITED";
  } else if (
    category === "Authentication" || signals.isMsalError ||
    AUTH_CODE_RE.test(rawCode) || AUTH_MSG_RE.test(message) ||
    (sourceError !== undefined && isAuthenticationError(sourceError))
  ) {
    code = "AUTH_ERROR";
  } else if (
    category === "Permission" || PERM_MSG_RE.test(message) ||
    (sourceError !== undefined && isPermissionError(sourceError))
  ) {
    code = "PERMISSION_DENIED";
  } else if (
    category === "NotFound" || NOT_FOUND_MSG_RE.test(message) ||
    (sourceError !== undefined && isNotFoundError(sourceError))
  ) {
    code = "NOT_FOUND";
  } else if (category === "Quota") {
    code = "TOOL_ERROR";
  } else if (
    category === "Server" || category === "Network" ||
    TRANSIENT_CODE_RE.test(rawCode) || TRANSIENT_MSG_RE.test(message)
  ) {
    code = "TRANSIENT_ERROR";
  } else {
    const isGraphClientErr =
      signals.isGraphError &&
      (category === "Validation" || category === "Conflict" ||
        (statusCode !== undefined && statusCode >= 400 && statusCode < 500));
    code = isGraphClientErr ? "TOOL_ERROR" : fallbackCode;
  }

  return createCliError({
    code,
    message,
    retryable: signals.uncertainWriteOutcome ? false : undefined,
    statusCode: code === "PATH_OUTSIDE_ROOT" ? undefined : code === "RATE_LIMITED" ? (statusCode ?? 429) : statusCode,
    retryAfterSeconds: code === "RATE_LIMITED" || code === "TRANSIENT_ERROR" ? retryAfterSeconds : undefined,
    hint:
      code === "PATH_OUTSIDE_ROOT"
        ? DEFAULT_HINTS.PATH_OUTSIDE_ROOT
        : signals.uncertainWriteOutcome
          ? (signals.hint ?? UNCERTAIN_WRITE_ACTION)
          : (signals.hint ?? DEFAULT_HINTS[code]),
    tool,
  });
}

function extractSignalsFromUnknown(error: unknown): ExtractedSignals {
  if (error instanceof GraphApiError) {
    return {
      message: error.message || "Microsoft Graph API error",
      code: error.code,
      category: error.category,
      statusCode: asHttpStatus(error.statusCode),
      retryAfterSeconds: extractRetryAfter(error, error.message),
      hint: normalizeHint(error.suggestedAction),
      isGraphError: true,
      uncertainWriteOutcome: error.uncertainWriteOutcome,
    };
  }
  const obj = asObj(error);
  if (obj) {
    const resp = asObj(obj.response);
    const nested = asObj(asObj(resp?.data)?.error) ?? asObj(obj.error);
    const message = firstStr(nested?.message, obj.errorMessage, obj.message, obj.error_description) ?? String(error);
    const errName = firstStr(obj.name) ?? "";
    return {
      message,
      code: firstStr(nested?.code, obj.errorCode, obj.code, obj.error),
      category: firstStr(obj.category),
      statusCode: asHttpStatus(obj.statusCode ?? obj.status ?? resp?.status),
      retryAfterSeconds: extractRetryAfter(error, message),
      hint: normalizeHint(obj.suggestedAction),
      isMsalError: MSAL_ERR_NAME_RE.test(errName) || (errName === "ServerError" && typeof obj.errorCode === "string"),
      isGraphError: Boolean(nested || resp),
      uncertainWriteOutcome:
        obj.uncertainWriteOutcome === true || UNCERTAIN_WRITE_MSG_RE.test(message),
    };
  }
  const message = typeof error === "string" ? error : String(error ?? "Unknown error");
  return {
    message,
    retryAfterSeconds: extractRetryAfter(undefined, message),
    uncertainWriteOutcome: UNCERTAIN_WRITE_MSG_RE.test(message),
  };
}

export const classifyCliError = (error: unknown, tool?: string): ClassifiedCliError =>
  classifyFromSignals(extractSignalsFromUnknown(error), error, "INTERNAL_ERROR", tool);

function parseToolErrorPayload(result: unknown): ExtractedSignals | null {
  const content = asObj(result)?.content;
  if (!Array.isArray(content)) return null;
  for (let i = content.length - 1; i >= 0; i--) {
    const text = firstStr(asObj(content[i])?.text);
    if (!text) continue;
    try {
      const parsed = asObj(JSON.parse(text));
      if (!parsed) continue;
      const errObj = asObj(parsed.error);
      if (errObj) {
        const message = firstStr(errObj.message, parsed.summary) ?? "Tool execution failed";
        return {
          message,
          code: firstStr(errObj.code),
          category: firstStr(errObj.category),
          statusCode: asHttpStatus(errObj.statusCode ?? parsed.statusCode),
          retryAfterSeconds: extractRetryAfter(errObj, message) ?? extractRetryAfter(parsed, message),
          hint: normalizeHint(errObj.suggestedAction) ?? normalizeHint(errObj.hint),
          isGraphError: true,
          uncertainWriteOutcome:
            errObj.uncertainWriteOutcome === true || UNCERTAIN_WRITE_MSG_RE.test(message),
        };
      }
      const base = firstStr(parsed.error, parsed.message);
      if (base) {
        const details = firstStr(parsed.details);
        const message = details ? `${base}: ${details}` : base;
        return {
          message,
          code: firstStr(parsed.code),
          statusCode: asHttpStatus(parsed.statusCode),
          retryAfterSeconds: extractRetryAfter(parsed, message),
          hint: normalizeHint(parsed.hint),
        };
      }
    } catch {
      // Non-JSON content item; continue searching or fall back to plain text.
    }
  }
  return null;
}

export function classifyToolErrorResult(toolName: string, result: unknown): ClassifiedCliError {
  const structured = parseToolErrorPayload(result);
  if (structured) {
    const synthetic = structured.code || structured.statusCode
      ? new GraphApiError(
          { error: { code: structured.code ?? "UnknownError", message: structured.message } },
          undefined,
          structured.statusCode,
          { uncertainWriteOutcome: structured.uncertainWriteOutcome },
        )
      : undefined;
    return classifyFromSignals(structured, synthetic, "TOOL_ERROR", toolName);
  }
  const rawText = extractText(result).trim() || `Tool "${toolName}" failed`;
  return classifyFromSignals(
    {
      message: rawText,
      retryAfterSeconds: extractRetryAfter(undefined, rawText),
      uncertainWriteOutcome: UNCERTAIN_WRITE_MSG_RE.test(rawText),
    },
    undefined,
    "TOOL_ERROR",
    toolName,
  );
}
