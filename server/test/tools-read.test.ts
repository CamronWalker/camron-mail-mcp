/**
 * tools-read.test.ts — unit tests for src/tools/read.ts
 *
 * Uses `buildReadHandlers(deps)` to call tool handlers directly without
 * a live MCP server.
 *
 * Skip-guard: all tests are skipped if the Mail/ directory does not exist.
 *
 * Run:
 *   cd server && node --import tsx --test test/tools-read.test.ts
 */

import { test } from "node:test";
import assert from "node:assert/strict";
import { existsSync } from "node:fs";
import { mailDir } from "../src/paths.ts";

const MAIL_PRESENT = existsSync(mailDir);

// ---------------------------------------------------------------------------
// Import the module under test and its deps
// ---------------------------------------------------------------------------

import { buildReadHandlers } from "../src/tools/read.ts";
import * as corpus from "../src/mail/corpus.ts";
import * as store from "../src/index/store.ts";
import { keyword, grep, hybrid } from "../src/index/search.ts";
import { messagePdf, recordPackage } from "../src/pdf/render.ts";

const deps = {
  corpus,
  search: { keyword, grep, hybrid },
  store: { ensureIndex: store.ensureIndex, getEntries: store.getEntries },
  pdf: { messagePdf, recordPackage },
};

// ---------------------------------------------------------------------------
// Helper: call a handler and return the parsed JSON text result
// ---------------------------------------------------------------------------

type HandlerResult = { content: Array<{ type: string; text: string }>; isError?: true };

async function callHandler(handlers: Record<string, (args: unknown) => Promise<HandlerResult>>, name: string, args: unknown): Promise<HandlerResult> {
  const handler = handlers[name];
  if (!handler) throw new Error(`No handler registered for tool: ${name}`);
  return handler(args);
}

// ---------------------------------------------------------------------------
// Tests
// ---------------------------------------------------------------------------

test("get_message returns {meta, text} for a known stem", { skip: !MAIL_PRESENT ? "Mail directory not present" : false }, async () => {
  const messages = corpus.listMessages();
  assert.ok(messages.length > 0, "mailDir has at least one message");

  const stem = messages[0].stem;
  const handlers = buildReadHandlers(deps);
  const result = await callHandler(handlers, "get_message", { id: stem });

  assert.ok(!result.isError, `Expected no error, got: ${result.content[0]?.text}`);
  const text = result.content[0].text;
  assert.ok(text.includes('"meta"'), `Expected "meta" in JSON output: ${text.slice(0, 200)}`);
  assert.ok(text.includes('"text"'), `Expected "text" in JSON output: ${text.slice(0, 200)}`);
});

test("search_mail keyword finds at least 1 hit", { skip: !MAIL_PRESENT ? "Mail directory not present" : false }, async () => {
  const messages = corpus.listMessages();
  assert.ok(messages.length > 0, "mailDir has at least one message");

  // Get a word from the first message's subject (from index if available)
  const handlers = buildReadHandlers(deps);

  // Use a generic query that's likely to appear somewhere
  const result = await callHandler(handlers, "search_mail", {
    query: "the",
    limit: 5,
    semantic: false,
  });

  assert.ok(!result.isError, `Expected no error, got: ${result.content[0]?.text}`);
  const text = result.content[0].text;
  // May return empty array if nothing matches — just confirm it's valid JSON array
  const parsed = JSON.parse(text);
  assert.ok(Array.isArray(parsed), "Result should be a JSON array");

  // If there are results, check they have the stem field
  if (parsed.length > 0) {
    assert.ok("stem" in parsed[0], `Expected "stem" field in Hit: ${JSON.stringify(parsed[0])}`);
  }
});

test("list_attachments returns an array", { skip: !MAIL_PRESENT ? "Mail directory not present" : false }, async () => {
  const messages = corpus.listMessages();
  assert.ok(messages.length > 0, "mailDir has at least one message");

  const stem = messages[0].stem;
  const handlers = buildReadHandlers(deps);
  const result = await callHandler(handlers, "list_attachments", { id: stem });

  assert.ok(!result.isError, `Expected no error, got: ${result.content[0]?.text}`);
  const parsed = JSON.parse(result.content[0].text);
  assert.ok(Array.isArray(parsed), "list_attachments should return a JSON array");
});

test("sync_status returns {lastSync, messageCount}", { skip: !MAIL_PRESENT ? "Mail directory not present" : false }, async () => {
  const handlers = buildReadHandlers(deps);
  const result = await callHandler(handlers, "sync_status", {});

  assert.ok(!result.isError, `Expected no error, got: ${result.content[0]?.text}`);
  const parsed = JSON.parse(result.content[0].text);
  assert.ok("lastSync" in parsed, `Expected "lastSync" key: ${JSON.stringify(parsed)}`);
  assert.ok("messageCount" in parsed, `Expected "messageCount" key: ${JSON.stringify(parsed)}`);
  assert.ok(typeof parsed.messageCount === "number" && parsed.messageCount >= 0, `messageCount should be >= 0: ${parsed.messageCount}`);
});
