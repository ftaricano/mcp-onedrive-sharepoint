import test from "node:test";
import assert from "node:assert/strict";
import { createServer } from "node:http";
import axios, { type AxiosError } from "axios";
import { GraphApiError, RetryHelper } from "../graph/error-handler.js";
import { CLI_EXIT_CODES, classifyCliError } from "../cli/errors.js";

/**
 * Local 127.0.0.1 HTTP fixture that sends 200 OK headers and a partial JSON
 * body, then stalls until the client times out or disconnects.
 *
 * axios 1.23.0 changed Node HTTP mid-body download timeouts from
 * ERR_BAD_RESPONSE (with response.status = 200) to ECONNABORTED (without
 * error.response). These tests verify how GraphApiError, RetryHelper, and
 * classifyCliError in src/ classify that error.
 */
async function startStalledBodyServer(t: test.TestContext) {
  let requests = 0;
  const server = createServer((req, res) => {
    requests++;
    req.resume();
    req.on("end", () => {
      res.writeHead(200, {
        "Content-Type": "application/json",
        "Content-Length": "1024",
      });
      res.write('{"partial":');
      // Intentionally omit res.end() to trigger a mid-body timeout.
    });
  });

  await new Promise<void>((resolve) => server.listen(0, "127.0.0.1", resolve));
  const address = server.address();
  assert.ok(address && typeof address !== "string");

  const oldNoProxy = process.env.NO_PROXY;
  process.env.NO_PROXY = oldNoProxy ? `${oldNoProxy},127.0.0.1` : "127.0.0.1";

  t.after(async () => {
    if (oldNoProxy === undefined) {
      delete process.env.NO_PROXY;
    } else {
      process.env.NO_PROXY = oldNoProxy;
    }
    server.closeAllConnections();
    await new Promise<void>((resolve) => server.close(() => resolve()));
  });

  return {
    baseURL: `http://127.0.0.1:${address.port}`,
    get requests() {
      return requests;
    },
  };
}

function toGraphApiError(error: unknown, context: string): GraphApiError {
  // Mirrors GraphClient's response error interceptor in src/graph/client.ts.
  const axiosError = error as AxiosError;
  const statusCode = axiosError.response?.status;
  const responseData = axiosError.response?.data;
  return new GraphApiError(responseData || error, context, statusCode);
}

test("mid-body HTTP timeout is classified as retryable Network ECONNABORTED", async (t) => {
  const fixture = await startStalledBodyServer(t);
  const client = axios.create({
    baseURL: fixture.baseURL,
    timeout: 80,
    proxy: false,
  });

  let captured: GraphApiError | undefined;
  try {
    await client.get("/stalled-body");
    assert.fail("Expected mid-body timeout to reject");
  } catch (error) {
    captured = toGraphApiError(error, "GET /stalled-body");
  }

  assert.ok(captured instanceof GraphApiError);
  assert.equal(captured.code, "ECONNABORTED");
  assert.equal(captured.statusCode, undefined);
  assert.equal(captured.category, "Network");
  assert.equal(captured.isRetryable, true);
  assert.equal(RetryHelper.shouldRetry(captured, 1, 3), true);

  const cliError = classifyCliError(captured, "get_file_metadata");
  assert.equal(cliError.envelope.error.code, "TRANSIENT_ERROR");
  assert.equal(cliError.exitCode, CLI_EXIT_CODES.TRANSIENT_ERROR);
  assert.equal(fixture.requests, 1);
});

test("RetryHelper retries a GET request after a mid-body HTTP timeout", async (t) => {
  const fixture = await startStalledBodyServer(t);
  const client = axios.create({
    baseURL: fixture.baseURL,
    timeout: 80,
    proxy: false,
  });

  await assert.rejects(
    RetryHelper.withRetry(
      async () => {
        try {
          return await client.get("/stalled-body");
        } catch (error) {
          throw toGraphApiError(error, "GET /stalled-body");
        }
      },
      "GET /stalled-body",
      2,
      10,
    ),
    (error: unknown) => {
      assert.ok(error instanceof GraphApiError);
      assert.equal(error.code, "ECONNABORTED");
      assert.equal(error.category, "Network");
      assert.equal(error.isRetryable, true);
      return true;
    },
  );

  assert.equal(fixture.requests, 2);
});
