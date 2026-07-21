/**
 * integration.test.ts — integration test for server tool wiring
 *
 * Builds a McpServer in-process, registers read and action tools via stubs,
 * and asserts that all 15 expected tools are present with correct annotations.
 */

import { test } from "node:test";
import assert from "node:assert";
import { McpServer } from "@modelcontextprotocol/sdk/server/mcp.js";
import { registerReadTools } from "../src/tools/read.ts";
import { registerActionTools } from "../src/tools/actions.ts";

// ---------------------------------------------------------------------------
// Stub deps — minimal implementations to register without crashing
// ---------------------------------------------------------------------------

const stubCorpus = {
  readMessage: () => null,
  entryIdOf: () => null,
  attachmentsOf: () => [],
  readIndexTsv: () => [],
  lastSync: () => "",
  listMessages: () => [],
  invalidateCache: () => {},
};

const stubBridge = {
  syncNow: async () => ({ stdout: "", code: 0 }),
  archive: async () => ({ ok: true, message: "" }),
  display: async () => ({ ok: true }),
};

const stubSearch = {
  keyword: () => [],
  grep: () => [],
  hybrid: async () => [],
};

const stubStore = {
  ensureIndex: async () => [],
  getEntries: () => [],
};

const stubPdf = {
  messagePdf: async () => "",
  recordPackage: async () => "",
};

// ---------------------------------------------------------------------------
// Expected tool names
// ---------------------------------------------------------------------------

const EXPECTED_TOOLS = [
  "search_mail",
  "grep_mail",
  "get_message",
  "get_message_html",
  "get_pdf",
  "get_record_package",
  "list_attachments",
  "get_attachment",
  "get_thread",
  "list_recent",
  "sync_status",
  "sync_now",
  "open_in_superhuman",
  "open_in_outlook",
  "complete_message",
];

// ---------------------------------------------------------------------------
// Build the server under test
// ---------------------------------------------------------------------------

function buildServer() {
  const server = new McpServer({ name: "test-server", version: "0.0.0" });

  registerReadTools(server, {
    corpus: stubCorpus as any,
    search: stubSearch as any,
    store: stubStore as any,
    pdf: stubPdf as any,
  });

  registerActionTools(server, {
    bridge: stubBridge,
    corpus: stubCorpus as any,
  });

  return server;
}

// ---------------------------------------------------------------------------
// Tests
// ---------------------------------------------------------------------------

test("all 15 expected tool names are registered", () => {
  const server = buildServer();
  const toolMap = (server as any)._registeredTools as Record<string, unknown>;
  const registeredNames = Object.keys(toolMap);

  for (const name of EXPECTED_TOOLS) {
    assert.ok(
      registeredNames.includes(name),
      `Expected tool "${name}" to be registered. Registered tools: ${registeredNames.join(", ")}`
    );
  }

  assert.strictEqual(
    registeredNames.length,
    15,
    `Expected exactly 15 tools registered, got ${registeredNames.length}: ${registeredNames.join(", ")}`
  );
});

test("read-only tools have readOnlyHint:true", () => {
  const server = buildServer();
  const toolMap = (server as any)._registeredTools as Record<string, { annotations?: { readOnlyHint?: boolean } }>;

  const readOnlyTools = ["search_mail", "get_message", "sync_status"];

  for (const name of readOnlyTools) {
    const tool = toolMap[name];
    assert.ok(tool, `Tool "${name}" should be registered`);
    assert.strictEqual(
      tool.annotations?.readOnlyHint,
      true,
      `Tool "${name}" should have readOnlyHint: true, got: ${JSON.stringify(tool.annotations)}`
    );
  }
});

test("complete_message has destructiveHint:true", () => {
  const server = buildServer();
  const toolMap = (server as any)._registeredTools as Record<string, { annotations?: { destructiveHint?: boolean } }>;

  const tool = toolMap["complete_message"];
  assert.ok(tool, `Tool "complete_message" should be registered`);
  assert.strictEqual(
    tool.annotations?.destructiveHint,
    true,
    `Tool "complete_message" should have destructiveHint: true, got: ${JSON.stringify(tool.annotations)}`
  );
});

test("action tools have readOnlyHint:false", () => {
  const server = buildServer();
  const toolMap = (server as any)._registeredTools as Record<string, { annotations?: { readOnlyHint?: boolean } }>;

  const actionTools = ["sync_now", "complete_message", "open_in_outlook", "open_in_superhuman"];

  for (const name of actionTools) {
    const tool = toolMap[name];
    assert.ok(tool, `Tool "${name}" should be registered`);
    assert.strictEqual(
      tool.annotations?.readOnlyHint,
      false,
      `Tool "${name}" should have readOnlyHint: false, got: ${JSON.stringify(tool.annotations)}`
    );
  }
});
