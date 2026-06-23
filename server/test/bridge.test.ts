/**
 * test/bridge.test.ts — unit tests for outlook/bridge.ts
 *
 * Tests only:
 *   1. validateEntryId — accept/reject various inputs
 *   2. archive/display with a bad id — must throw BEFORE spawning (no child process)
 *
 * Live COM tests (actual archive/display against Outlook) are performed in
 * Task 12 live verification — not here, because they mutate the mailbox.
 *
 * Run: node --import tsx --test test/bridge.test.ts
 */

import { test, describe } from "node:test";
import assert from "node:assert";
import { validateEntryId, archive, display } from "../src/outlook/bridge.ts";

// ---------------------------------------------------------------------------
// validateEntryId
// ---------------------------------------------------------------------------

describe("validateEntryId", () => {
  // Valid inputs
  test("accepts a realistic-looking 40-char hex id", () => {
    const id = "0000000012AB34CD56EF78901234567890ABCDEF";
    assert.strictEqual(validateEntryId(id), true);
  });

  test("accepts a 20-char hex id (minimum length)", () => {
    assert.strictEqual(validateEntryId("A".repeat(20)), true);
  });

  test("accepts a 512-char hex id (maximum length)", () => {
    assert.strictEqual(validateEntryId("A".repeat(512)), true);
  });

  test("accepts lower-case hex", () => {
    assert.strictEqual(validateEntryId("abcdef1234567890abcd"), true);
  });

  test("accepts mixed-case hex", () => {
    assert.strictEqual(validateEntryId("ABCDef1234567890ABCdef1234567890"), true);
  });

  // Invalid inputs
  test("rejects id with a space and shell metachar", () => {
    assert.strictEqual(validateEntryId("a & calc"), false);
  });

  test("rejects id with a path traversal component", () => {
    assert.strictEqual(validateEntryId("../x"), false);
  });

  test("rejects empty string", () => {
    assert.strictEqual(validateEntryId(""), false);
  });

  test("rejects string shorter than 20 chars", () => {
    assert.strictEqual(validateEntryId("ABCDEF1234"), false);
  });

  test("rejects string longer than 512 chars", () => {
    assert.strictEqual(validateEntryId("A".repeat(513)), false);
  });

  test("rejects id with a semicolon", () => {
    assert.strictEqual(validateEntryId("ABCDEF1234567890AB;CD"), false);
  });

  test("rejects id with a pipe character", () => {
    assert.strictEqual(validateEntryId("ABCDEF1234567890AB|CD"), false);
  });

  test("rejects id with a newline", () => {
    assert.strictEqual(validateEntryId("ABCDEF1234567890\nABCD"), false);
  });

  test("rejects id with a dot", () => {
    // dots are not hex — ensure they are rejected
    assert.strictEqual(validateEntryId("ABCDEF1234567890AB.D"), false);
  });
});

// ---------------------------------------------------------------------------
// archive / display — bad id must throw BEFORE spawning
// ---------------------------------------------------------------------------

describe("archive with invalid id", () => {
  test("rejects synchronously (throws) for 'a & calc'", async () => {
    await assert.rejects(
      () => archive("a & calc"),
      (err: unknown) => {
        assert.ok(err instanceof Error);
        assert.ok(
          err.message.includes("Invalid EntryID"),
          `unexpected message: ${err.message}`
        );
        return true;
      }
    );
  });

  test("rejects synchronously (throws) for path traversal '../x'", async () => {
    await assert.rejects(
      () => archive("../x"),
      (err: unknown) => {
        assert.ok(err instanceof Error);
        return true;
      }
    );
  });

  test("rejects for empty string", async () => {
    await assert.rejects(() => archive(""), (err: unknown) => {
      assert.ok(err instanceof Error);
      return true;
    });
  });
});

describe("display with invalid id", () => {
  test("rejects synchronously (throws) for 'a & calc'", async () => {
    await assert.rejects(
      () => display("a & calc"),
      (err: unknown) => {
        assert.ok(err instanceof Error);
        assert.ok(err.message.includes("Invalid EntryID"));
        return true;
      }
    );
  });

  test("rejects for empty string", async () => {
    await assert.rejects(() => display(""), (err: unknown) => {
      assert.ok(err instanceof Error);
      return true;
    });
  });
});
