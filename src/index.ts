import { McpServer } from "@modelcontextprotocol/sdk/server/mcp.js";
import { StdioServerTransport } from "@modelcontextprotocol/sdk/server/stdio.js";
import { registerGraphTools } from "./tools/graph.js";
import { registerLocalTools } from "./tools/local.js";
import { registerWriteTools } from "./tools/write.js";

const server = new McpServer({
  name: "m365-files",
  version: "3.0.0",
});

registerLocalTools(server);
registerGraphTools(server);
registerWriteTools(server);

async function main() {
  const transport = new StdioServerTransport();
  await server.connect(transport);
  console.error("m365-files MCP server running on stdio (v3.0.0)");
}

main().catch((e) => {
  console.error(e);
  process.exit(1);
});
