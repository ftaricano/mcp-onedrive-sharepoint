import test from "node:test";
import assert from "node:assert/strict";
import { createServer as createHttpsServer, Agent } from "node:https";
import { createServer as createHttpServer } from "node:http";
import { connect, type ConnectionOptions } from "node:tls";
import { execFileSync } from "node:child_process";
import { mkdtempSync, readFileSync, rmSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { createRequire } from "node:module";
import { Readable } from "node:stream";
import type { AxiosInstance } from "axios";
import { GraphClient, type UploadOptions } from "../graph/client.js";
import { GraphApiError, RetryHelper } from "../graph/error-handler.js";
import {
  __setAuthInstanceForTests,
  type MicrosoftGraphAuth,
} from "../auth/microsoft-graph-auth.js";
import { toolErrorResponse } from "../graph/contracts.js";
import {
  CLI_EXIT_CODES,
  classifyCliError,
  classifyToolErrorResult,
} from "../cli/errors.js";

const require = createRequire(import.meta.url);
const { version: AXIOS_VERSION } = require("axios/package.json") as {
  version: string;
};
const [AXIOS_MAJOR, AXIOS_MINOR] = AXIOS_VERSION.split(".").map((n) =>
  Number.parseInt(n, 10),
);
const AXIOS_MID_BODY_IS_ECONNABORTED =
  AXIOS_MAJOR > 1 || (AXIOS_MAJOR === 1 && AXIOS_MINOR >= 23);

type HttpMethod = "GET" | "POST" | "PUT" | "PATCH" | "DELETE";
type FaultMode =
  | "timeout-before-headers"
  | "timeout-mid-body"
  | "dropped-conn"
  | "408-empty"
  | "408-timed-out"
  | "200-graph-server-error"
  | "200-graph-service-unavailable"
  | "429-always"
  | "429-once"
  | "429-then-404-then-200"
  | "429-concurrent-404"
  | "500"
  | "502"
  | "503"
  | "504";

// Generate a single self-signed TLS cert for loopback GraphClient tests
// (no external network, no credentials; matches upload-single-attempt.test.ts
// so OpenSSL works identically on macOS and Linux CI).
const LOOPBACK_TLS = (() => {
  const dir = mkdtempSync(join(tmpdir(), "acme-write-retry-"));
  const keyPath = join(dir, "fixture.key");
  const certPath = join(dir, "fixture.crt");
  try {
    execFileSync(
      "openssl",
      [
        "req",
        "-x509",
        "-newkey",
        "rsa:2048",
        "-nodes",
        "-keyout",
        keyPath,
        "-out",
        certPath,
        "-days",
        "1",
        "-subj",
        "/CN=graph.microsoft.com",
        "-addext",
        "subjectAltName=DNS:graph.microsoft.com",
      ],
      { stdio: "ignore" },
    );
    return {
      key: readFileSync(keyPath),
      cert: readFileSync(certPath),
    };
  } finally {
    rmSync(dir, { recursive: true, force: true });
  }
})();

interface FixtureOptions {
  retryAfterHeader?: string;
  fastBackoff?: boolean;
}

async function createLoopbackFixture(
  t: test.TestContext,
  mode: FaultMode,
  options: FixtureOptions = {},
) {
  let requests = 0;
  const requestTimes: number[] = [];

  const server = createHttpsServer(
    { key: LOOPBACK_TLS.key, cert: LOOPBACK_TLS.cert },
    (req, res) => {
      requests++;
      requestTimes.push(Date.now());
      const attempt = requests;
      req.resume();
      req.on("end", () => {
        if (mode === "timeout-before-headers") {
          return;
        }
        if (mode === "timeout-mid-body") {
          res.writeHead(200, {
            "Content-Type": "application/json",
            "Content-Length": "1024",
          });
          res.write('{"partial":');
          return;
        }
        if (mode === "dropped-conn") {
          req.socket.destroy();
          return;
        }
        if (mode === "408-empty") {
          res.writeHead(408);
          res.end();
          return;
        }
        if (mode === "408-timed-out") {
          res.writeHead(408, { "Content-Type": "application/json" });
          res.end(
            JSON.stringify({
              error: {
                code: "RequestTimeout",
                message: "Request timed out while waiting for upstream",
              },
            }),
          );
          return;
        }
        if (mode === "200-graph-server-error") {
          res.writeHead(200, { "Content-Type": "application/json" });
          res.end(
            JSON.stringify({
              error: {
                code: "InternalServerError",
                message: "Graph backend error inside 200 envelope",
              },
            }),
          );
          return;
        }
        if (mode === "200-graph-service-unavailable") {
          res.writeHead(200, { "Content-Type": "application/json" });
          res.end(
            JSON.stringify({
              error: {
                code: "ServiceUnavailable",
                message: "Graph service temporarily unavailable",
              },
            }),
          );
          return;
        }
        if (mode === "429-always" || (mode === "429-once" && attempt === 1)) {
          const headers: Record<string, string> = {
            "Content-Type": "application/json",
          };
          if (options.retryAfterHeader !== undefined) {
            headers["Retry-After"] = options.retryAfterHeader;
          }
          res.writeHead(429, headers);
          res.end(
            JSON.stringify({
              error: { code: "TooManyRequests", message: "Rate limited" },
            }),
          );
          return;
        }
        if (mode === "429-once" && attempt > 1) {
          res.writeHead(200, { "Content-Type": "application/json" });
          res.end(JSON.stringify({ id: "acme-created", ok: true }));
          return;
        }
        if (mode === "429-then-404-then-200") {
          if (attempt === 1) {
            const headers: Record<string, string> = {
              "Content-Type": "application/json",
            };
            if (options.retryAfterHeader !== undefined) {
              headers["Retry-After"] = options.retryAfterHeader;
            }
            res.writeHead(429, headers);
            res.end(
              JSON.stringify({
                error: { code: "TooManyRequests", message: "Rate limited" },
              }),
            );
            return;
          }
          if (attempt === 2) {
            res.writeHead(404, { "Content-Type": "application/json" });
            res.end(
              JSON.stringify({
                error: { code: "ItemNotFound", message: "Folder not found" },
              }),
            );
            return;
          }
          res.writeHead(200, { "Content-Type": "application/json" });
          res.end(JSON.stringify({ id: "acme-after-404", ok: true }));
          return;
        }
        if (mode === "429-concurrent-404") {
          const isConcurrentProbe = (req.url || "").includes("concurrent-404");
          if (isConcurrentProbe) {
            res.writeHead(404, { "Content-Type": "application/json" });
            res.end(
              JSON.stringify({
                error: { code: "ItemNotFound", message: "Missing item" },
              }),
            );
            return;
          }
          if (attempt === 1) {
            const headers: Record<string, string> = {
              "Content-Type": "application/json",
            };
            if (options.retryAfterHeader !== undefined) {
              headers["Retry-After"] = options.retryAfterHeader;
            }
            res.writeHead(429, headers);
            res.end(
              JSON.stringify({
                error: { code: "TooManyRequests", message: "Rate limited" },
              }),
            );
            return;
          }
          res.writeHead(200, { "Content-Type": "application/json" });
          res.end(JSON.stringify({ id: "acme-retried", ok: true }));
          return;
        }
        const status = Number.parseInt(mode, 10);
        const codeMap: Record<number, string> = {
          500: "InternalServerError",
          502: "BadGateway",
          503: "ServiceUnavailable",
          504: "GatewayTimeout",
        };
        res.writeHead(status, { "Content-Type": "application/json" });
        res.end(
          JSON.stringify({
            error: {
              code: codeMap[status] ?? "ServiceError",
              message: `Simulated HTTP ${status}`,
            },
          }),
        );
      });
    },
  );

  await new Promise<void>((resolve) =>
    server.listen(0, "127.0.0.1", resolve),
  );
  const address = server.address();
  assert.ok(address && typeof address !== "string");
  const fixturePort = address.port;

  class LoopbackAgent extends Agent {
    createConnection(connOptions: ConnectionOptions) {
      return connect({
        ...connOptions,
        host: "127.0.0.1",
        port: fixturePort,
        servername: "graph.microsoft.com",
        ca: LOOPBACK_TLS.cert,
      });
    }
  }

  const agent = new LoopbackAgent({
    keepAlive: false,
    ca: LOOPBACK_TLS.cert,
  });

  const oldNoProxy = process.env.NO_PROXY;
  process.env.NO_PROXY = oldNoProxy ? `${oldNoProxy},127.0.0.1` : "127.0.0.1";

  const origGetRetryDelay = RetryHelper.getRetryDelay as (
    attempt: number,
    baseDelay?: number,
    retryAfterSeconds?: number,
  ) => number;
  if (options.fastBackoff !== false) {
    RetryHelper.getRetryDelay = (
      attempt: number,
      _baseDelay?: number,
      retryAfterSeconds?: number,
    ) => origGetRetryDelay.call(RetryHelper, attempt, 10, retryAfterSeconds);
  }

  __setAuthInstanceForTests({
    getAccessToken: async () => "fictional-token",
  } as unknown as MicrosoftGraphAuth);

  const client = new GraphClient();
  const instance = (client as unknown as { axios: AxiosInstance }).axios;
  instance.defaults.proxy = false;
  instance.defaults.httpsAgent = agent;

  t.after(async () => {
    RetryHelper.getRetryDelay = origGetRetryDelay;
    await client.cleanup();
    __setAuthInstanceForTests(null);
    if (oldNoProxy === undefined) {
      delete process.env.NO_PROXY;
    } else {
      process.env.NO_PROXY = oldNoProxy;
    }
    agent.destroy();
    server.closeAllConnections();
    await new Promise<void>((resolve) => server.close(() => resolve()));
  });

  return {
    client,
    get requests() {
      return requests;
    },
    requestTimes,
  };
}

function invokeMethod(
  client: GraphClient,
  method: HttpMethod,
  timeout = 60,
): Promise<unknown> {
  if (method === "GET") {
    return client.get("/drives/acme-drive/items/acme-item", undefined, {
      timeout,
    });
  }
  if (method === "POST") {
    return client.post(
      "/drives/acme-drive/items/acme-item/children",
      { name: "fictional-folder", folder: {} },
      { timeout },
    );
  }
  if (method === "PUT") {
    return client.put(
      "/drives/acme-drive/root:/fictional.txt:/content",
      "fictional-body",
      { timeout },
    );
  }
  if (method === "PATCH") {
    return client.patch(
      "/drives/acme-drive/items/acme-item",
      { name: "fictional-renamed.txt" },
      { timeout },
    );
  }
  return client.delete("/drives/acme-drive/items/acme-item", { timeout });
}

function assertUncertainWriteError(error: unknown, toolName: string): void {
  assert.ok(error instanceof GraphApiError, "Expected GraphApiError");
  assert.equal(error.isRetryable, false);
  assert.match(error.message, /may have already been applied on the server/i);
  assert.match(error.message, /verify.*before retrying/i);
  assert.match(error.suggestedAction ?? "", /verify.*before retrying/i);

  const directCli = classifyCliError(error, toolName);
  assert.notEqual(directCli.envelope.error.code, "TRANSIENT_ERROR");
  assert.equal(directCli.envelope.error.code, "INTERNAL_ERROR");
  assert.equal(directCli.envelope.error.retryable, false);
  assert.equal(directCli.exitCode, CLI_EXIT_CODES.INTERNAL_ERROR);
  assert.match(directCli.envelope.error.hint ?? "", /verify.*before retrying/i);
  assert.doesNotMatch(
    directCli.envelope.error.hint ?? "",
    /Retry the command with backoff/i,
  );

  const viaTool = classifyToolErrorResult(
    toolName,
    toolErrorResponse(toolName, error),
  );
  assert.notEqual(viaTool.envelope.error.code, "TRANSIENT_ERROR");
  assert.equal(viaTool.envelope.error.code, "INTERNAL_ERROR");
  assert.equal(viaTool.envelope.error.retryable, false);
  assert.equal(viaTool.exitCode, CLI_EXIT_CODES.INTERNAL_ERROR);
}

const WRITE_METHODS: HttpMethod[] = ["POST", "PUT", "PATCH", "DELETE"];
const ALL_METHODS: HttpMethod[] = ["GET", ...WRITE_METHODS];

for (const fault of [
  "timeout-before-headers",
  "timeout-mid-body",
  "dropped-conn",
  "408-empty",
  "408-timed-out",
  "200-graph-server-error",
  "200-graph-service-unavailable",
  "500",
  "502",
  "503",
  "504",
] as const) {
  for (const method of WRITE_METHODS) {
    test(`${method} does not retry on ${fault} and warns of uncertain write outcome`, async (t) => {
      const f = await createLoopbackFixture(t, fault);
      let caught: unknown;
      try {
        await invokeMethod(f.client, method);
        assert.fail(`Expected ${method} to reject on ${fault}`);
      } catch (err) {
        caught = err;
      }
      assert.equal(
        f.requests,
        1,
        `${method} must send exactly 1 request on ${fault}, got ${f.requests}`,
      );
      assertUncertainWriteError(caught, "write_tool");
    });
  }
}

for (const fault of [
  "timeout-before-headers",
  "dropped-conn",
  "429-always",
  "503",
] as const) {
  test(`GET retains current retry behavior (3 attempts) on ${fault}`, async (t) => {
    const f = await createLoopbackFixture(t, fault);
    await assert.rejects(invokeMethod(f.client, "GET"), GraphApiError);
    assert.equal(f.requests, 3);
  });
}

test("GET mid-body timeout matches axios version retry behavior", async (t) => {
  const f = await createLoopbackFixture(t, "timeout-mid-body");
  await assert.rejects(invokeMethod(f.client, "GET"), (error: unknown) => {
    assert.ok(error instanceof GraphApiError);
    assert.equal(
      error.code,
      AXIOS_MID_BODY_IS_ECONNABORTED ? "ECONNABORTED" : "ERR_BAD_RESPONSE",
    );
    return true;
  });
  assert.equal(f.requests, AXIOS_MID_BODY_IS_ECONNABORTED ? 3 : 1);
});

for (const method of ALL_METHODS) {
  test(`${method} retries HTTP 429 up to 3 attempts`, async (t) => {
    const f = await createLoopbackFixture(t, "429-always");
    await assert.rejects(invokeMethod(f.client, method), (error: unknown) => {
      assert.ok(error instanceof GraphApiError);
      assert.equal(error.statusCode, 429);
      const cli = classifyCliError(error, "throttled_tool");
      assert.equal(cli.envelope.error.code, "RATE_LIMITED");
      assert.equal(cli.exitCode, CLI_EXIT_CODES.RATE_LIMITED);
      return true;
    });
    assert.equal(f.requests, 3);
  });
}

test("POST on HTTP 429 honors Retry-After header before retrying", async (t) => {
  const f = await createLoopbackFixture(t, "429-once", {
    retryAfterHeader: "1",
  });
  const response = await f.client.post(
    "/drives/acme-drive/items/acme-item/children",
    { name: "fictional-folder", folder: {} },
    { timeout: 500 },
  );
  assert.equal(response.success, true);
  assert.equal(f.requests, 2);
  const elapsedMs = f.requestTimes[1] - f.requestTimes[0];
  assert.ok(
    elapsedMs >= 900,
    `Expected Retry-After: 1 delay >= 900ms, got ${elapsedMs}ms`,
  );
});

test("GET preserves existing behavior on HTTP 408 and 200 Graph server errors", async (t) => {
  const f408 = await createLoopbackFixture(t, "408-timed-out");
  await assert.rejects(invokeMethod(f408.client, "GET"), (error: unknown) => {
    assert.ok(error instanceof GraphApiError);
    assert.equal(error.statusCode, 408);
    assert.equal(error.uncertainWriteOutcome, false);
    const cli = classifyCliError(error, "get_file_metadata");
    assert.equal(cli.envelope.error.code, "TRANSIENT_ERROR");
    assert.equal(cli.exitCode, CLI_EXIT_CODES.TRANSIENT_ERROR);
    return true;
  });
  assert.equal(f408.requests, 1);

  for (const mode of [
    "200-graph-server-error",
    "200-graph-service-unavailable",
  ] as const) {
    const fRead = await createLoopbackFixture(t, mode);
    await assert.rejects(
      invokeMethod(fRead.client, "GET"),
      (error: unknown) => {
        assert.ok(error instanceof GraphApiError);
        assert.equal(error.statusCode, undefined);
        assert.equal(error.uncertainWriteOutcome, false);
        assert.equal(error.isRetryable, true);
        return true;
      },
    );
    assert.equal(fRead.requests, 3);
  }
});

test("HTTP 429 updates client rate-limit delay so subsequent requests on the same GraphClient wait for Retry-After", async (t) => {
  const f = await createLoopbackFixture(t, "429-once", {
    retryAfterHeader: "1",
  });

  // First request fails after a single attempt (retries: 1) with HTTP 429 + Retry-After: 1.
  await assert.rejects(
    f.client.post(
      "/drives/acme-drive/items/acme-item/children",
      { name: "fictional-folder", folder: {} },
      { retries: 1, timeout: 500 },
    ),
    (error: unknown) => {
      assert.ok(error instanceof GraphApiError);
      assert.equal(error.statusCode, 429);
      return true;
    },
  );
  assert.equal(f.requests, 1);

  // A different request on the same GraphClient must still honor the shared rateLimitDelay.
  const followUp = await f.client.get(
    "/drives/acme-drive/items/acme-item",
    undefined,
    { retries: 1, timeout: 500 },
  );
  assert.equal(followUp.success, true);
  assert.equal(f.requests, 2);
  const elapsedMs = f.requestTimes[1] - f.requestTimes[0];
  assert.ok(
    elapsedMs >= 900,
    `Expected shared client Retry-After delay >= 900ms, got ${elapsedMs}ms`,
  );
});

test("HTTP 429 followed by 404 does not repeat Retry-After wait on a third request", async (t) => {
  const f = await createLoopbackFixture(t, "429-then-404-then-200", {
    retryAfterHeader: "1",
  });

  // 1) Initial request receives 429 with Retry-After: 1 (no auto-retry).
  await assert.rejects(
    f.client.post(
      "/drives/acme-drive/items/acme-item/children",
      { name: "fictional-folder", folder: {} },
      { retries: 1, timeout: 500 },
    ),
    (error: unknown) => {
      assert.ok(error instanceof GraphApiError);
      assert.equal(error.statusCode, 429);
      return true;
    },
  );
  assert.equal(f.requests, 1);

  // 2) Next request waits for Retry-After (~1s) and receives 404 (does not clear rateLimitDelay).
  await assert.rejects(
    f.client.get("/drives/acme-drive/items/missing-folder", undefined, {
      retries: 1,
      timeout: 500,
    }),
    (error: unknown) => {
      assert.ok(error instanceof GraphApiError);
      assert.equal(error.statusCode, 404);
      return true;
    },
  );
  assert.equal(f.requests, 2);
  const firstWaitMs = f.requestTimes[1] - f.requestTimes[0];
  assert.ok(
    firstWaitMs >= 900,
    `Expected request 2 to honor Retry-After: 1 (>= 900ms), got ${firstWaitMs}ms`,
  );

  // 3) Third request after the deadline has already passed must proceed without a second 1s wait.
  const third = await f.client.get(
    "/drives/acme-drive/items/acme-item",
    undefined,
    { retries: 1, timeout: 500 },
  );
  assert.equal(third.success, true);
  assert.equal(f.requests, 3);
  const secondGapMs = f.requestTimes[2] - f.requestTimes[1];
  assert.ok(
    secondGapMs < 500,
    `Expected request 3 not to wait a second Retry-After (< 500ms), got ${secondGapMs}ms`,
  );
});

test("concurrent request waking at the end of Retry-After does not cause a second Retry-After wait", async (t) => {
  const f = await createLoopbackFixture(t, "429-concurrent-404", {
    retryAfterHeader: "1",
    fastBackoff: false,
  });

  // Override RetryHelper.getRetryDelay slightly above 1000ms (1150ms) so the
  // concurrent request wakes at ~1000ms (right at the end of Retry-After)
  // before the retried POST re-enters handleRateLimit at ~1150ms.
  const origDelay = RetryHelper.getRetryDelay;
  RetryHelper.getRetryDelay = () => 1150;
  t.after(() => {
    RetryHelper.getRetryDelay = origDelay;
  });

  const postPromise = f.client.post(
    "/drives/acme-drive/items/acme-item/children",
    { name: "fictional-folder", folder: {} },
    { retries: 2, timeout: 500 },
  );

  // Wait until the server has received request #1 and the client has processed
  // the 429 Retry-After header, then start a concurrent request that blocks in
  // handleRateLimit until ~1000ms and receives 404 (leaving rateLimitDelay set).
  const waitStart = Date.now();
  while (f.requests < 1 && Date.now() - waitStart < 2000) {
    await new Promise((resolve) => setTimeout(resolve, 10));
  }
  assert.equal(f.requests, 1, "Expected initial POST to reach server");
  await new Promise((resolve) => setTimeout(resolve, 50));

  const concurrentPromise = assert.rejects(
    f.client.get("/drives/acme-drive/items/concurrent-404", undefined, {
      retries: 1,
      timeout: 500,
    }),
    (error: unknown) => {
      assert.ok(error instanceof GraphApiError);
      assert.equal(error.statusCode, 404);
      return true;
    },
  );

  const [postResult] = await Promise.all([postPromise, concurrentPromise]);
  assert.equal(postResult.success, true);
  assert.equal(f.requests, 3);
  const concurrentWaitMs = f.requestTimes[1] - f.requestTimes[0];
  assert.ok(
    concurrentWaitMs >= 900,
    `Expected concurrent request to wait for Retry-After (>= 900ms), got ${concurrentWaitMs}ms`,
  );
  // Before the fix, the concurrent request reset the rate-limit timestamp at
  // ~1000ms, forcing the POST retry to sleep a second ~1000ms window.
  const retryGapAfterConcurrentMs = f.requestTimes[2] - f.requestTimes[1];
  assert.ok(
    retryGapAfterConcurrentMs < 600,
    `Expected POST retry not to wait a second Retry-After (< 600ms after concurrent request), got ${retryGapAfterConcurrentMs}ms`,
  );
});

test("POST with explicit idempotent: true retries like a read; default POST does not", async (t) => {
  const fReadOnly = await createLoopbackFixture(t, "timeout-before-headers");
  await assert.rejects(
    fReadOnly.client.post(
      "/search/query",
      { requests: [] },
      { timeout: 60, idempotent: true } as Record<string, unknown>,
    ),
    GraphApiError,
  );
  assert.equal(fReadOnly.requests, 3);

  const fDefault = await createLoopbackFixture(t, "timeout-before-headers");
  await assert.rejects(
    fDefault.client.post("/search/query", { requests: [] }, { timeout: 60 }),
    (error: unknown) => {
      assertUncertainWriteError(error, "global_search");
      return true;
    },
  );
  assert.equal(fDefault.requests, 1);
});

test("GraphClient.batch retries only when every sub-request is GET", async (t) => {
  const fReadOnly = await createLoopbackFixture(t, "timeout-before-headers");
  const readOnlyInstance = (
    fReadOnly.client as unknown as { axios: AxiosInstance }
  ).axios;
  readOnlyInstance.defaults.timeout = 60;
  await assert.rejects(
    fReadOnly.client.batch([
      { id: "1", method: "GET", url: "/me" },
      { id: "2", method: "GET", url: "/me/drive" },
    ]),
    GraphApiError,
  );
  assert.equal(fReadOnly.requests, 3);

  const fMixed = await createLoopbackFixture(t, "timeout-before-headers");
  const mixedInstance = (fMixed.client as unknown as { axios: AxiosInstance })
    .axios;
  mixedInstance.defaults.timeout = 60;
  await assert.rejects(
    fMixed.client.batch([
      { id: "1", method: "GET", url: "/me" },
      { id: "2", method: "POST", url: "/me/drive/root/children", body: {} },
    ]),
    (error: unknown) => {
      assertUncertainWriteError(error, "batch_operations");
      return true;
    },
  );
  assert.equal(fMixed.requests, 1);
});

test("large-file chunk PUT (direct axios.put) does not retry dropped-conn/503, but retries 429", async (t) => {
  const origGetRetryDelay = RetryHelper.getRetryDelay as (
    attempt: number,
    baseDelay?: number,
    retryAfterSeconds?: number,
  ) => number;
  RetryHelper.getRetryDelay = (
    attempt: number,
    _baseDelay?: number,
    retryAfterSeconds?: number,
  ) => origGetRetryDelay.call(RetryHelper, attempt, 10, retryAfterSeconds);

  const oldNoProxy = process.env.NO_PROXY;
  process.env.NO_PROXY = oldNoProxy ? `${oldNoProxy},127.0.0.1` : "127.0.0.1";

  t.after(() => {
    RetryHelper.getRetryDelay = origGetRetryDelay;
    if (oldNoProxy === undefined) {
      delete process.env.NO_PROXY;
    } else {
      process.env.NO_PROXY = oldNoProxy;
    }
  });

  type ChunkUploader = {
    uploadChunksFromStream(
      stream: NodeJS.ReadableStream,
      uploadUrl: string,
      fileSize: number,
      chunkSize: number,
      options: UploadOptions,
    ): Promise<{ success: boolean }>;
  };

  for (const chunkFault of ["dropped-conn", "503", "429-once"] as const) {
    let chunkReqs = 0;
    const chunkServer = createHttpServer((req, res) => {
      chunkReqs++;
      const attempt = chunkReqs;
      req.resume();
      req.on("end", () => {
        if (chunkFault === "dropped-conn") {
          req.socket.destroy();
          return;
        }
        if (chunkFault === "503") {
          res.writeHead(503, { "Content-Type": "application/json" });
          res.end(
            JSON.stringify({
              error: { code: "ServiceUnavailable", message: "Busy" },
            }),
          );
          return;
        }
        if (attempt === 1) {
          res.writeHead(429, { "Content-Type": "application/json" });
          res.end(
            JSON.stringify({
              error: { code: "TooManyRequests", message: "Throttled" },
            }),
          );
          return;
        }
        res.writeHead(200, { "Content-Type": "application/json" });
        res.end(JSON.stringify({ id: "acme-chunked", name: "big.bin" }));
      });
    });

    await new Promise<void>((resolve) =>
      chunkServer.listen(0, "127.0.0.1", resolve),
    );
    const addr = chunkServer.address();
    assert.ok(addr && typeof addr !== "string");
    const uploadUrl = `http://127.0.0.1:${addr.port}/chunk`;

    const client = new GraphClient();
    const uploader = client as unknown as ChunkUploader;
    const body = Buffer.from("fictional-chunk");

    try {
      if (chunkFault === "429-once") {
        const res = await uploader.uploadChunksFromStream(
          Readable.from([body]),
          uploadUrl,
          body.length,
          body.length,
          { retries: 3, timeout: 500 },
        );
        assert.equal(res.success, true);
        assert.equal(chunkReqs, 2);
      } else {
        await assert.rejects(
          uploader.uploadChunksFromStream(
            Readable.from([body]),
            uploadUrl,
            body.length,
            body.length,
            { retries: 3, timeout: 500 },
          ),
          (error: unknown) => {
            assertUncertainWriteError(error, "upload_file");
            return true;
          },
        );
        assert.equal(chunkReqs, 1);
      }
    } finally {
      await client.cleanup();
      chunkServer.closeAllConnections();
      await new Promise<void>((resolve) => chunkServer.close(() => resolve()));
    }
  }
});
