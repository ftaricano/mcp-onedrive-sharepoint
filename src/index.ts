#!/usr/bin/env node

/**
 * MCP OneDrive/SharePoint Server
 * Unified Microsoft Graph API server for OneDrive and SharePoint operations
 */

import { Server } from "@modelcontextprotocol/sdk/server/index.js";
import { StdioServerTransport } from "@modelcontextprotocol/sdk/server/stdio.js";
import { resolve } from "node:path";
import { fileURLToPath } from "node:url";
import {
  CallToolRequestSchema,
  ErrorCode,
  ListToolsRequestSchema,
  McpError,
} from "@modelcontextprotocol/sdk/types.js";
// Import configuration and initialization
import { bootstrap, prewarmAuth } from "./core/bootstrap.js";
import { resetGraphClient } from "./graph/client.js";
import { createUserFriendlyError } from "./graph/error-handler.js";
import { toolErrorResponse } from "./graph/contracts.js";
import {
  getToolRegistry,
  ToolHandler,
  ToolResult,
} from "./tools/registry.js";

class McpOneDriveSharePointServer {
  private server: Server;

  constructor() {
    this.server = new Server(
      {
        name: "mcp-onedrive-sharepoint",
        version: "1.0.0",
        description:
          "Microsoft Graph MCP Server for OneDrive and SharePoint operations",
      },
      {
        capabilities: {
          tools: {},
        },
      },
    );

    this.setupRequestHandlers();
  }

  private setupRequestHandlers(): void {
    // List available tools
    this.server.setRequestHandler(ListToolsRequestSchema, async () => {
      return {
        tools: this.getAllTools(),
      };
    });

    // Handle tool execution
    this.server.setRequestHandler(CallToolRequestSchema, async (request) => {
      try {
        await this.ensureInitialized();
        return await this.handleToolCall(
          request.params.name,
          request.params.arguments || {},
        );
      } catch (error) {
        throw new McpError(
          ErrorCode.InternalError,
          `Error executing tool ${request.params.name}: ${createUserFriendlyError(error)}`,
        );
      }
    });
  }

  private getAllTools() {
    return getToolRegistry().tools;
  }

  private getAllHandlers(): Record<string, ToolHandler> {
    return getToolRegistry().handlers;
  }

  private async ensureInitialized(): Promise<void> {
    try {
      await bootstrap();
    } catch (error) {
      console.error(
        "Failed to initialize server:",
        createUserFriendlyError(error),
      );
      throw error;
    }
  }

  private async handleToolCall(
    toolName: string,
    args: Record<string, unknown>,
  ): Promise<ToolResult> {
    const handlers = this.getAllHandlers();
    const handler = handlers[toolName];

    if (!handler) {
      throw new McpError(ErrorCode.MethodNotFound, `Unknown tool: ${toolName}`);
    }

    try {
      const result = await handler(args);

      // Ensure result has the expected MCP response format
      if (!result || typeof result !== "object") {
        throw new Error("Handler returned invalid response format");
      }

      if (!result.content || !Array.isArray(result.content)) {
        throw new Error("Handler response missing required content array");
      }

      return result;
    } catch (error) {
      console.error(
        createUserFriendlyError(`Error in tool ${toolName}:`),
        createUserFriendlyError(error),
      );

      // Return error in MCP format
      return toolErrorResponse(toolName, error);
    }
  }

  async start(): Promise<void> {
    const transport = new StdioServerTransport();
    await this.server.connect(transport);
    console.error("MCP OneDrive/SharePoint Server running on stdio");

    // Prewarm auth in background so the first tool call finds a hot token.
    prewarmAuth();
  }

  async cleanup(): Promise<void> {
    try {
      // Clean up Graph client resources
      resetGraphClient();
      console.error("Server cleanup completed");
    } catch (error) {
      console.error("Error during cleanup:", createUserFriendlyError(error));
    }
  }
}

// Handle process signals for graceful shutdown
async function setupSignalHandlers(
  server: McpOneDriveSharePointServer,
): Promise<void> {
  const signals = ["SIGINT", "SIGTERM", "SIGQUIT"];

  for (const signal of signals) {
    process.on(signal, async () => {
      console.error(`Received ${signal}, shutting down gracefully...`);
      await server.cleanup();
      process.exit(0);
    });
  }

  // Handle uncaught exceptions
  process.on("uncaughtException", async (error) => {
    console.error("Uncaught exception:", createUserFriendlyError(error));
    await server.cleanup();
    process.exit(1);
  });

  // Handle unhandled promise rejections
  process.on("unhandledRejection", async (reason) => {
    console.error("Unhandled rejection:", createUserFriendlyError(reason));
    await server.cleanup();
    process.exit(1);
  });
}

// Main execution
async function main(): Promise<void> {
  try {
    const server = new McpOneDriveSharePointServer();

    // Setup signal handlers for graceful shutdown
    await setupSignalHandlers(server);

    // Start the server
    await server.start();
  } catch (error) {
    console.error(
      "Failed to start MCP OneDrive/SharePoint Server:",
      createUserFriendlyError(error),
    );
    process.exit(1);
  }
}

// Export for testing
function isMainModule(moduleUrl: string, argvPath = process.argv[1]): boolean {
  if (!argvPath) return false;
  return resolve(fileURLToPath(moduleUrl)) === resolve(argvPath);
}

export { McpOneDriveSharePointServer, isMainModule };

// Run if this is the main module
if (isMainModule(import.meta.url)) {
  main().catch((error) => {
    console.error("Fatal error:", createUserFriendlyError(error));
    process.exit(1);
  });
}
