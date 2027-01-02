import test from "node:test";
import assert from "node:assert/strict";
import { spawn } from "node:child_process";
import { resolve } from "node:path";
import { PassThrough } from "node:stream";
import { StdioServerTransport } from "@modelcontextprotocol/sdk/server/stdio.js";

import { McpOneDriveSharePointServer } from "../index.js";
import { MicrosoftGraphAuth } from "../auth/microsoft-graph-auth.js";
import { resetGraphClient } from "../graph/client.js";

interface JsonRpcResponse {
  jsonrpc: string;
  id?: number | string | null;
  result?: Record<string, unknown>;
  error?: { code: number; message: string; data?: unknown };
}

function createLineReader(stream: NodeJS.ReadableStream) {
  let buffer = "";
  const lines: string[] = [];
  const waiters: Array<(line: string) => void> = [];

  stream.setEncoding("utf8");
  stream.on("data", (chunk: string) => {
    buffer += chunk;
    let idx = buffer.indexOf("\n");
    while (idx !== -1) {
      const line = buffer.slice(0, idx).replace(/\r$/, "");
      buffer = buffer.slice(idx + 1);
      if (line.length > 0) {
        const waiter = waiters.shift();
        if (waiter) {
          waiter(line);
        } else {
          lines.push(line);
        }
      }
      idx = buffer.indexOf("\n");
    }
  });

  return {
    nextJson(timeoutMs = 5000): Promise<JsonRpcResponse> {
      const existing = lines.shift();
      if (existing !== undefined) {
        return Promise.resolve(JSON.parse(existing) as JsonRpcResponse);
      }
      return new Promise((resolveLine, rejectLine) => {
        const timer = setTimeout(() => {
          const pos = waiters.indexOf(onLine);
          if (pos !== -1) waiters.splice(pos, 1);
          rejectLine(new Error(`Timed out after ${timeoutMs}ms waiting for stdio JSON-RPC line`));
        }, timeoutMs);
        const onLine = (line: string) => {
          clearTimeout(timer);
          try {
            resolveLine(JSON.parse(line) as JsonRpcResponse);
          } catch (err) {
            rejectLine(err);
          }
        };
        waiters.push(onLine);
      });
    },
  };
}

test("stdio server subprocess lists tools and rejects malformed JSON-RPC without credentials or network", async (t) => {
  const entry = resolve("build/index.js");
  const sitesExample = resolve("config/sites.example.json");

  const env: NodeJS.ProcessEnv = {
    PATH: process.env.PATH,
    HOME: process.env.HOME,
    MCP_TOOL_PROFILE: "core",
    MCP_SITES_CONFIG_PATH: sitesExample,
  };

  const child = spawn(process.execPath, [entry], {
    env,
    stdio: ["pipe", "pipe", "pipe"],
  });

  let stderrText = "";
  child.stderr.setEncoding("utf8");
  child.stderr.on("data", (chunk: string) => {
    stderrText += chunk;
  });

  t.after(async () => {
    if (child.exitCode === null && !child.killed) {
      child.kill("SIGTERM");
      await new Promise<void>((resolveExit) => {
        const timer = setTimeout(() => {
          if (child.exitCode === null) child.kill("SIGKILL");
          resolveExit();
        }, 2000);
        child.once("exit", () => {
          clearTimeout(timer);
          resolveExit();
        });
      });
    }
  });

  const reader = createLineReader(child.stdout);

  // 1) Initialize handshake
  child.stdin.write(
    JSON.stringify({
      jsonrpc: "2.0",
      id: 1,
      method: "initialize",
      params: {
        protocolVersion: "2024-11-05",
        capabilities: {},
        clientInfo: { name: "acme-stdio-test", version: "1.0.0" },
      },
    }) + "\n",
  );
  const initResp = await reader.nextJson(5000);
  assert.equal(initResp.id, 1);
  assert.ok(initResp.result, `Expected initialize result, stderr=${stderrText}`);
  const serverInfo = initResp.result.serverInfo as { name?: string };
  assert.equal(serverInfo?.name, "mcp-onedrive-sharepoint");

  child.stdin.write(
    JSON.stringify({ jsonrpc: "2.0", method: "notifications/initialized" }) + "\n",
  );

  // 2) List tools over real stdio
  child.stdin.write(
    JSON.stringify({ jsonrpc: "2.0", id: 2, method: "tools/list", params: {} }) + "\n",
  );
  const listResp = await reader.nextJson(5000);
  assert.equal(listResp.id, 2);
  assert.ok(listResp.result);
  const tools = listResp.result.tools as Array<{ name: string }>;
  assert.ok(Array.isArray(tools) && tools.length >= 10);
  assert.ok(tools.some((tool) => tool.name === "resolve_site"));
  assert.ok(tools.some((tool) => tool.name === "health_check"));

  // 3) Malformed JSON and malformed JSON-RPC frame (missing method) are rejected without crashing
  child.stdin.write("{not-valid-json\n");
  child.stdin.write(JSON.stringify({ jsonrpc: "2.0", id: 99 }) + "\n");

  // 4) Invalid tools/call schema is rejected by Zod request validation before bootstrap/network
  child.stdin.write(
    JSON.stringify({
      jsonrpc: "2.0",
      id: 3,
      method: "tools/call",
      params: { name: 123, arguments: {} },
    }) + "\n",
  );
  const badCallResp = await reader.nextJson(5000);
  assert.equal(badCallResp.id, 3);
  assert.ok(badCallResp.error, "Expected JSON-RPC error for malformed tools/call params");
  assert.ok(
    badCallResp.error.code === -32602 || badCallResp.error.code === -32603,
    `Expected JSON-RPC error code -32602 or -32603, got ${badCallResp.error.code}`,
  );
  assert.match(badCallResp.error.message, /string|invalid/i);

  // 5) Server remains alive and responsive after malformed inputs
  child.stdin.write(
    JSON.stringify({ jsonrpc: "2.0", id: 4, method: "tools/list", params: {} }) + "\n",
  );
  const listAgain = await reader.nextJson(5000);
  assert.equal(listAgain.id, 4);
  assert.ok(Array.isArray(listAgain.result?.tools));
});

test("stdio transport executes resolve_site locally without network or real credentials and rejects malformed JSON-RPC", async (t) => {
  const prevEnv = {
    MICROSOFT_GRAPH_CLIENT_ID: process.env.MICROSOFT_GRAPH_CLIENT_ID,
    MICROSOFT_GRAPH_TENANT_ID: process.env.MICROSOFT_GRAPH_TENANT_ID,
    MICROSOFT_GRAPH_CLIENT_SECRET: process.env.MICROSOFT_GRAPH_CLIENT_SECRET,
    MCP_SITES_CONFIG_PATH: process.env.MCP_SITES_CONFIG_PATH,
    MCP_TOOL_PROFILE: process.env.MCP_TOOL_PROFILE,
  };

  process.env.MICROSOFT_GRAPH_CLIENT_ID = "00000000-0000-0000-0000-000000000001";
  process.env.MICROSOFT_GRAPH_TENANT_ID = "00000000-0000-0000-0000-000000000002";
  process.env.MICROSOFT_GRAPH_CLIENT_SECRET = "fictional-local-test-secret";
  process.env.MCP_SITES_CONFIG_PATH = resolve("config/sites.example.json");
  process.env.MCP_TOOL_PROFILE = "core";

  // Stub prototype before bootstrap() calls initializeAuth() so zero network
  // calls occur (never contacts login.microsoftonline.com or Graph).
  const origGetAccessToken = MicrosoftGraphAuth.prototype.getAccessToken;
  MicrosoftGraphAuth.prototype.getAccessToken = async () => "fictional-in-memory-token";

  const clientToServer = new PassThrough();
  const serverToClient = new PassThrough();
  const transport = new StdioServerTransport(clientToServer, serverToClient);

  const serverWrapper = new McpOneDriveSharePointServer();
  const sdkServer = (
    serverWrapper as unknown as {
      server: { connect: (t: StdioServerTransport) => Promise<void>; close: () => Promise<void> };
    }
  ).server;

  const transportErrors: Error[] = [];
  await sdkServer.connect(transport);
  const origOnError = transport.onerror;
  transport.onerror = (err) => {
    transportErrors.push(err);
    origOnError?.(err);
  };

  t.after(async () => {
    MicrosoftGraphAuth.prototype.getAccessToken = origGetAccessToken;
    await sdkServer.close();
    clientToServer.end();
    serverToClient.end();
    resetGraphClient();
    for (const [k, v] of Object.entries(prevEnv)) {
      if (v === undefined) {
        delete process.env[k];
      } else {
        process.env[k] = v;
      }
    }
  });

  const reader = createLineReader(serverToClient);

  // Initialize
  clientToServer.write(
    JSON.stringify({
      jsonrpc: "2.0",
      id: 1,
      method: "initialize",
      params: {
        protocolVersion: "2024-11-05",
        capabilities: {},
        clientInfo: { name: "acme-pipe-test", version: "1.0.0" },
      },
    }) + "\n",
  );
  const initResp = await reader.nextJson(5000);
  assert.equal(initResp.id, 1);
  assert.ok(initResp.result);

  // Call resolve_site with an explicit fictional siteId (zero network, no Graph call)
  const fictionalSiteId =
    "contoso.sharepoint.com,00000000-0000-0000-0000-000000000000,11111111-1111-1111-1111-111111111111";
  clientToServer.write(
    JSON.stringify({
      jsonrpc: "2.0",
      id: 2,
      method: "tools/call",
      params: {
        name: "resolve_site",
        arguments: { siteId: fictionalSiteId },
      },
    }) + "\n",
  );
  const callResp = await reader.nextJson(5000);
  assert.equal(callResp.id, 2);
  assert.ok(callResp.result, `Unexpected error: ${JSON.stringify(callResp.error)}`);
  const content = callResp.result.content as Array<{ type: string; text: string }>;
  assert.equal(content.length, 1);
  const payload = JSON.parse(content[0].text) as {
    resolved: boolean;
    site?: { siteId: string; resolutionSource: string };
  };
  assert.equal(payload.resolved, true);
  assert.equal(payload.site?.siteId, fictionalSiteId);
  assert.equal(payload.site?.resolutionSource, "site_id");

  // Malformed JSON-RPC rejected by JSONRPCMessageSchema (Zod) via transport.onerror
  clientToServer.write(JSON.stringify({ jsonrpc: "2.0", id: 42 }) + "\n");
  clientToServer.write(
    JSON.stringify({ jsonrpc: "2.0", id: 3, method: "tools/list", params: {} }) + "\n",
  );
  const listResp = await reader.nextJson(5000);
  assert.equal(listResp.id, 3);
  assert.ok(Array.isArray(listResp.result?.tools));
  assert.ok(
    transportErrors.length >= 1,
    "Expected malformed JSON-RPC frame to trigger Zod validation error on transport",
  );
});
