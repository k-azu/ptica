import { resolve } from "node:path";
import { Server } from "@modelcontextprotocol/sdk/server/index.js";
import { StdioServerTransport } from "@modelcontextprotocol/sdk/server/stdio.js";
import { CallToolRequestSchema, ListToolsRequestSchema, type ListToolsResult } from "@modelcontextprotocol/sdk/types.js";
import { toolErrorBody } from "@ptica/host-tools";
import { bridgeRequest } from "./bridge.ts";
import { errorContent, toolContent } from "./mcp-content.ts";

const index = process.argv.indexOf("--workspace");
const root = resolve(index >= 0 ? (process.argv[index + 1] ?? ".") : process.cwd());
const server = new Server({ name: "ptica", version: "0.0.1" }, { capabilities: { tools: {} } });
server.setRequestHandler(ListToolsRequestSchema, async () => (await bridgeRequest(root, "/tools")) as ListToolsResult);
server.setRequestHandler(CallToolRequestSchema, async (request) => {
  try {
    const value = await bridgeRequest(root, "/call", { name: request.params.name, arguments: request.params.arguments ?? {} });
    return toolContent(request.params.name, value);
  } catch (error) {
    return errorContent(toolErrorBody(error));
  }
});
void server.connect(new StdioServerTransport()).catch((error) => {
  console.error(error);
  process.exitCode = 1;
});
