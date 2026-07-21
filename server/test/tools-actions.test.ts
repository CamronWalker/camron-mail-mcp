/**
 * tools-actions.test.ts — unit tests for src/tools/actions.ts
 *
 * Uses fake bridge + fake corpus to avoid any live COM calls.
 *
 * Run:
 *   cd server && node --import tsx --test test/tools-actions.test.ts
 */

import { test } from "node:test";
import assert from "node:assert/strict";

import { McpServer } from "@modelcontextprotocol/sdk/server/mcp.js";
import { buildActionHandlers, registerActionTools } from "../src/tools/actions.ts";
import type { Bridge, ActionDeps } from "../src/tools/actions.ts";

// ---------------------------------------------------------------------------
// Fake bridge
// ---------------------------------------------------------------------------

let archiveCallCount = 0;

const fakeBridge: Bridge = {
  syncNow: async () => ({ stdout: "Sync done", code: 0 }),
  archive: async (id: string) => {
    archiveCallCount++;
    return { ok: true, message: `OK archived ${id}` };
  },
  display: async (_id: string) => ({ ok: true }),
};

// ---------------------------------------------------------------------------
// Fake corpus
// ---------------------------------------------------------------------------

const FAKE_ENTRY_ID = "AABBCC112233445566778899AABBCC112233445566778899";

const fakeCorpus = {
  readMessage: (id: string) => {
    if (id === "test-stem")
      return {
        meta: {
          superhuman: "superhuman://mail/thread/CONVID123",
          entryid: FAKE_ENTRY_ID,
        },
        text: "hello",
        file: "x.html",
        stem: "test-stem",
        html: "",
      };
    return null;
  },
  entryIdOf: (id: string) => (id === "test-stem" ? FAKE_ENTRY_ID : null),
  invalidateCache: () => {},
};

const deps = { bridge: fakeBridge, corpus: fakeCorpus };

// ---------------------------------------------------------------------------
// Helper
// ---------------------------------------------------------------------------

type HandlerResult = {
  content: Array<{ type: string; text: string }>;
  isError?: true;
};

// ---------------------------------------------------------------------------
// Tests
// ---------------------------------------------------------------------------

test("complete_message resolves entryId and calls bridge.archive once", async () => {
  archiveCallCount = 0;
  const handlers = buildActionHandlers(deps);
  const result = (await handlers["complete_message"]({ id: "test-stem" })) as HandlerResult;

  assert.ok(!result.isError, `Expected no error, got: ${result.content[0]?.text}`);
  const parsed = JSON.parse(result.content[0].text);
  assert.strictEqual(parsed.ok, true, `Expected ok: true in result: ${JSON.stringify(parsed)}`);
  assert.strictEqual(archiveCallCount, 1, `Expected archive to be called once, was called ${archiveCallCount} times`);
});

test("complete_message rejects unknown id", async () => {
  const handlers = buildActionHandlers(deps);
  const result = (await handlers["complete_message"]({ id: "nonexistent" })) as HandlerResult;

  assert.ok(result.isError, "Expected isError: true");
  const text = result.content[0].text;
  assert.ok(
    text.toLowerCase().includes("not found") || text.includes("Message not found"),
    `Expected error text to include "not found": ${text}`
  );
});

test("sync_now returns stdout", async () => {
  const handlers = buildActionHandlers(deps);
  const result = (await handlers["sync_now"]({})) as HandlerResult;

  assert.ok(!result.isError, `Expected no error, got: ${result.content[0]?.text}`);
  const text = result.content[0].text;
  assert.ok(text.includes("Sync done"), `Expected "Sync done" in result text: ${text}`);
});

test("open_in_superhuman rejects missing id", async () => {
  const handlers = buildActionHandlers(deps);
  const result = (await handlers["open_in_superhuman"]({ id: "nonexistent" })) as HandlerResult;

  assert.ok(result.isError, "Expected isError: true for unknown id");
});

test("open_in_superhuman rejects hostile link (command injection attempt)", async () => {
  // A corpus entry whose superhuman URL contains shell metacharacters.
  // The handler must return isError:true and must NOT call execFile.
  let execFileCalled = false;

  const hostileLink = `superhuman://x" & calc & "`;
  const hostileCorpus: ActionDeps["corpus"] = {
    readMessage: (id: string) => {
      if (id === "hostile-stem")
        return {
          meta: { superhuman: hostileLink, entryid: "FAKE" },
          text: "hostile",
          file: "hostile.html",
          stem: "hostile-stem",
          html: "",
        };
      return null;
    },
    entryIdOf: (id: string) => (id === "hostile-stem" ? "FAKE" : null),
    invalidateCache: () => {},
  };

  // Wrap bridge to detect if execFile path is triggered via bridge.display
  // (execFile inside open_in_superhuman is module-internal; we verify via
  //  the isError guard instead — no process should be spawned).
  const handlers = buildActionHandlers({
    bridge: fakeBridge,
    corpus: hostileCorpus,
  });

  const result = (await handlers["open_in_superhuman"]({ id: "hostile-stem" })) as HandlerResult;

  assert.ok(result.isError, `Expected isError: true for hostile link, got: ${JSON.stringify(result)}`);
  // execFile is not injectable in this handler; we verify via the guard logic
  // by confirming the result came back as an error without throwing.
  assert.ok(
    result.content[0].text.toLowerCase().includes("valid superhuman link") ||
    result.content[0].text.toLowerCase().includes("error"),
    `Error message should describe the validation failure: ${result.content[0].text}`
  );
});

test("complete_message has destructiveHint: true", () => {
  const testServer = new McpServer({ name: "test", version: "0.0.0" });
  registerActionTools(testServer, deps);

  const registeredTools = (testServer as unknown as {
    _registeredTools: Record<string, { annotations?: { readOnlyHint?: boolean; destructiveHint?: boolean } }>;
  })._registeredTools;

  assert.ok(registeredTools && typeof registeredTools === "object", "_registeredTools should be an object");
  assert.ok("complete_message" in registeredTools, "complete_message should be registered");

  const tool = registeredTools["complete_message"];
  assert.ok(tool, "complete_message tool entry should exist");
  assert.strictEqual(
    tool.annotations?.destructiveHint,
    true,
    `Expected destructiveHint: true on complete_message, got: ${JSON.stringify(tool.annotations)}`
  );
  assert.strictEqual(
    tool.annotations?.readOnlyHint,
    false,
    `Expected readOnlyHint: false on complete_message, got: ${JSON.stringify(tool.annotations)}`
  );
});
