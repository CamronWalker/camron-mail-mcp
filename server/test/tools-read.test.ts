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

  const handlers = buildReadHandlers(deps);

  // Try a set of common terms likely to appear in real mail corpus.
  // Use keyword (non-semantic) search so results come from actual indexed body text.
  const CANDIDATE_TERMS = ["Schedule", "Wellington", "the", "email", "project"];
  let parsed: unknown[] = [];

  for (const term of CANDIDATE_TERMS) {
    const result = await callHandler(handlers, "search_mail", {
      query: term,
      limit: 5,
      semantic: false,
    });

    assert.ok(!result.isError, `Expected no error for query "${term}", got: ${result.content[0]?.text}`);
    const candidate = JSON.parse(result.content[0].text);
    assert.ok(Array.isArray(candidate), "Result should be a JSON array");

    if (candidate.length > 0) {
      parsed = candidate;
      break;
    }
  }

  // If the corpus has messages, at least one term must match.
  // An empty result across ALL candidate terms means the index is broken.
  if (messages.length > 0) {
    assert.ok(
      parsed.length > 0,
      `search_mail returned 0 hits across all candidate terms [${CANDIDATE_TERMS.join(", ")}] — corpus has ${messages.length} messages but none matched`
    );
    assert.ok("stem" in (parsed[0] as Record<string, unknown>), `Expected "stem" field in first hit: ${JSON.stringify(parsed[0])}`);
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
