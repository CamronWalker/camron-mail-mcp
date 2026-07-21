import { McpServer } from "@modelcontextprotocol/sdk/server/mcp.js";
import { StdioServerTransport } from "@modelcontextprotocol/sdk/server/stdio.js";
import * as corpus from "./mail/corpus.ts";
import { ensureIndex, getEntries } from "./index/store.ts";
import { keyword, grep, hybrid } from "./index/search.ts";
import { messagePdf, recordPackage } from "./pdf/render.ts";
import * as bridge from "./outlook/bridge.ts";
import { registerReadTools } from "./tools/read.ts";
import { registerActionTools } from "./tools/actions.ts";

process.on("unhandledRejection", e => console.error(e));
process.on("uncaughtException", e => console.error(e));

const server = new McpServer({
  name: "camron-mail-mcp",
  version: "0.1.0",
});

// Kick index build in background — tools call ensureIndex() themselves
ensureIndex().catch(() => {}); // non-blocking; ignore startup errors

registerReadTools(server, {
  corpus,
  search: { keyword, grep, hybrid },
  store: { ensureIndex, getEntries },
  pdf: { messagePdf, recordPackage },
});

registerActionTools(server, {
  bridge,
  corpus,
});

const transport = new StdioServerTransport();
await server.connect(transport);
