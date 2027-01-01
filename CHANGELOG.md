# Changelog

All notable changes to this project are documented in this file.
The format is based on [Keep a Changelog](https://keepachangelog.com/en/1.1.0/),
and this project follows [Semantic Versioning](https://semver.org/).

## [Unreleased]

- Stop automatic retries on mutating requests (`POST`, `PUT`, `PATCH`, `DELETE`, non-read-only `$batch`, and chunked uploads) after timeouts, dropped connections, network errors without an HTTP response, `HTTP 408`, `5xx` responses (other than `507`), or Graph server errors without an HTTP status; keep retries on `HTTP 429` honoring `Retry-After` (clamped to `MAX_RETRY_AFTER_SECONDS`, including shared client rate-limit delay via `updateRateLimitInfo`) and explicit read-only `POST` opt-in (`idempotent: true`). Mark uncertain write failures with a verification warning and classify them as non-retryable `INTERNAL_ERROR` (exit `1`) instead of `TRANSIENT_ERROR` in the CLI.

- Remove URL userinfo from all output and reject credential-bearing URLs inside pagination cursors; preserve the endpoint-specific `search` option when paginating site discovery.

- Preserve SharePoint identifiers by recognizing JOSE JWT headers; validate embedded cursor credentials and omit continuation URLs from diagnostics while preserving MCP/CLI pagination.

### Security

- Preserve validated Graph pagination and delta cursors in known protocol fields
  through MCP and CLI redaction. Reject credential-bearing queries and bind
  paginated handler continuations to the requested collection path.

- Redact registered authentication credentials after ordinary assignments and
  punctuation, including quoted and escaped diagnostics, without treating
  arbitrary file names as schemes.

- Cover the IANA HTTP authentication scheme registry and Microsoft/AWS extensions
  in standalone credential redaction, including opaque DPoP access tokens. Derive
  regression coverage from the shared immutable scheme catalogue.

- Mask the first standalone authentication credential even before diagnostic prose,
  preserving its suffix and JSON boundaries. Restrict standalone schemes to a
  registered set so ordinary multiword file names remain readable; unknown
  schemes continue to be masked in authentication headers.

- Mask signed download URLs, authentication query values and authorization headers
  in tool responses, CLI output and diagnostics; retain URL host and path only.
  Signed URLs in output are diagnostic values and must not be reused for requests.
- Apply the same token field pattern to objects and embedded JSON diagnostics,
  including `refresh_token` and `id_token`, while preserving Graph error codes.
- Redact sensitive fields inside escaped JSON string literals in diagnostics,
  errors and audit logs, including multiple serialization layers. Bound excessive
  nesting with a masked value rather than returning uninspected text.
- Preserve the association between authorization header names and quoted values
  while masking diagnostics, without consuming adjacent JSON fields.
- Unify sensitive field masking across objects, assignments, quoted values,
  headers and escaped diagnostics, including passwords and client secrets.
  Mask standalone JWT-shaped values and all SharePoint query strings, including
  unknown signing parameter names, while retaining URL host/path. Ordinary Graph
  error codes are preserved via an explicit public diagnostic-code allowlist;
  unknown code values and all code query/equals assignments are masked.

- Authorization, Proxy-Authorization and WWW-Authenticate output preserves only
  the scheme plus `***`, masking every parameter through end of line or the full
  quoted/JSON value. This includes Digest, AWS4-HMAC-SHA256 and unknown schemes;
  external JSON metadata remains separate from the masked header value.
- Standalone authentication schemes share one credential grammar for token68,
  quoted values and parameter lists, including unknown scheme names and escaped
  diagnostics. The scheme stays visible while its credential becomes `***`.

### Added

- `download_file` / `upload_file`: compute and return SHA-256 digests (`sha256` and `size` on `download_file`, verifying bytes written to `outputPath`; streamed `localSha256` and `localSize` on `upload_file`), and add optional `upload_file` `verify` (boolean, default `false`, CLI `--verify`) for fail-closed read-after-write verification of remote `size`, `eTag`, `cTag`, and `sha256Hash` when available.

- CLI (`ods batch`): run bounded NDJSON batches (`{"id"?: string, "tool": string, "args"?: object}`) from `stdin` (or `--file` / `--in` constrained to `MCP_LOCAL_FILE_ROOT`) in a single Node process with one in-memory MSAL auth/client initialization, controlled concurrency (`--concurrency 1..5`, default `3`), optional `--fail-fast`, fail-closed limits (`MAX_BATCH_ITEMS=100`, `MAX_BATCH_LINE_BYTES=64 KiB`, `MAX_BATCH_BYTES=1 MiB`, no nested `"batch"`), per-item `inputSchema` validation and alias resolution, mandatory redaction on both success and error lines, and semantic exit codes.

- `list_files`: add optional bounded recursive traversal (`recursive?: boolean`, default `false`; `maxDepth?: integer 1..10`, default `3`; `maxItems?: integer 1..1000`, default `200`) with fail-closed validation, `itemId` cycle detection, and `truncated` / `truncationReason` (`"maxItems"` | `"maxDepth"`) signaling, while keeping non-recursive behavior 100% backwards-compatible.

- CLI (`ods`): standardize all failures (missing command, unknown tool, invalid
  arguments, local path root escapes, auth/permission errors, not found, rate
  limiting, transient upstream/network errors, handler `isError` envelopes, and
  internal exceptions) to emit a single redacted JSON error envelope
  (`{"ok":false,"error":{...}}`) on `stdout`, a single-line redacted diagnostic
  (`Error [<code>]: <message>`) on `stderr`, and semantic exit codes (`0`
  success, `1` internal, `2` input/tool/path, `3` auth/permission, `4` not
  found, `5` rate-limited/transient). Calling `ods` with no arguments now prints
  usage on `stderr`, emits `INVALID_ARGS` JSON on `stdout`, and exits with code
  `2`.

- CLI (`ods`): validate arguments against each tool's `inputSchema` (unknown
  flags with typo suggestions, missing required fields, basic types, and `enum`
  values) before authenticating, exiting with code `2` and redacted errors;
  add backwards-compatible ergonomic aliases (`--path`, `--id`, `--out`, `--in`,
  `--file`) with fail-closed conflict detection.

- Upload and download results expose `file.eTag` and `file.cTag` (null when absent).
  Downloads read metadata first and send `If-Match` when an eTag is available.
  This conditional request applies to download only. `upload_file` exposes the
  resulting tags but does not accept an expected eTag or enforce conditional upload;
  conditional upload remains a separate follow-up.
  Version tags identify the remote item; they are not a local content checksum.
- `upload_file` / `UploadOptions.retryPolicy`: optional `default|single-attempt`
  policy shared by CLI and MCP. `single-attempt` accepts files smaller than 4 MiB
  in an existing destination folder, sends at most one simple PUT with no
  redirects, and returns errors without retry, folder creation or upload sessions.
  Invalid policies and sizes at or above 4 MiB fail before any Graph write.
  Errors may follow an applied write; no rollback, CAS or exactly-once guarantee.
  Omitted/default policy retains existing behavior, including large uploads.

### Fixed

- `list_files` (`recursive: true`): unify item ID validation in `src/tools/files/list-recursive.ts` by reusing `isSafeDriveItemId` from `src/tools/files/integrity.ts` (rejecting `%`, whitespace, `.`, `..`, path/query separators, and control characters).
- `upload_file` (`verify: true`): enforce fail-closed read-after-write verification requiring `remote.id === item.id`, rejecting `"."` in `isSafeDriveItemId`, rejecting non-string `remote.eTag`/`remote.cTag`, and failing closed when upload-returned `eTag`/`cTag` is missing, empty, or mismatched on read-after-write.
- CLI (`ods`): map HTTP `507` (`InsufficientStorage` / `Quota`) to `TOOL_ERROR` (exit code `2`) instead of `TRANSIENT_ERROR`, prioritize authoritative HTTP status codes (including `404`) over message heuristics, guard `extractRetryAfter` against cyclic error chains with a `WeakSet`, and open `--file`/`--in` inputs in `ods batch` with `O_NONBLOCK` to avoid blocking on FIFOs.
- `list_files` (`recursive: true`): require an explicit `folder` facet (`Boolean(item.folder)`) before traversing child items and reject `"."` item IDs alongside `".."`.

### Changed

- Modularize `src/tools/sharepoint/` into cohesive submodules (`shared.ts`, `sites.ts`, `lists.ts`, `items.ts`) behind a thin `src/tools/sharepoint/index.ts` aggregator preserving 100% of the v1 public API, schemas, flags, and JSON output formats.
- Eliminate all remaining ESLint warnings across the repository (clean TypeScript types, dead-import cleanup, and redundant regex escapes) and enforce `eslint . --max-warnings 0` in `package.json`.
- Modularize `src/tools/files/` into cohesive submodules (`shared.ts`, `read.ts`, `transfer.ts`, `manage.ts`, `sharing.ts`, `integrity.ts`, `list-recursive.ts`) behind `src/tools/files/index.ts`, preserving 100% of the v1 public API, schemas, flags, and JSON output formats.

- Upgrade MSAL Node to 7.0.0 and require Node.js 20 or newer.
- Documentation: Quickstart with plain environment variables, a tools table,
  English `AGENTS.md`, `CONTRIBUTING.md`, and issue and pull request templates.
- Credential error messages, the `ods auth` / `setup-auth` notices and the
  `health_check` `authMethod` field no longer refer to a specific secret manager;
  they name the `MICROSOFT_GRAPH_*` environment variables instead.

## [1.0.1] - 2026-09-25

### Security

- Validate the destination of every authenticated Microsoft Graph request.
  The client now sends a request (and fetches or attaches the access token)
  only when the effective URL is `https://graph.microsoft.com/v1.0/...` or
  `https://graph.microsoft.com/beta/...` on the default port, without
  userinfo. Absolute `pageToken` values in `list_files`, `search_files`,
  `discover_sites`, `list_site_lists` and `list_items`, and `@odata.nextLink`
  values followed by the client, that point anywhere else are rejected with a
  validation error. Graph nextLinks and relative tokens keep working as before.

[Unreleased]: https://github.com/ftaricano/mcp-onedrive-sharepoint/compare/v1.0.1...HEAD
[1.0.1]: https://github.com/ftaricano/mcp-onedrive-sharepoint/releases/tag/v1.0.1
