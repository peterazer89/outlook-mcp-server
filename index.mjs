import { StdioServerTransport } from "@modelcontextprotocol/sdk/server/stdio.js";
import { createOutlookServer } from "./tools.mjs";

const server = createOutlookServer();
const transport = new StdioServerTransport();
await server.connect(transport);
