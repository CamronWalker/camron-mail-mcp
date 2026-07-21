/**
 * test/pdf.test.ts — integration test for pdf/render.ts
 *
 * Tests messagePdf against a real message from the corpus.
 * Skipped gracefully if:
 *   - mailDir is missing, OR
 *   - no browser (Edge/Chrome) is installed
 *
 * Run: node --import tsx --test test/pdf.test.ts
 */

import { test, describe } from "node:test";
import assert from "node:assert";
import fs from "node:fs";
import path from "node:path";
import { mailDir } from "../src/paths.ts";
import { listMessages } from "../src/mail/corpus.ts";
import { messagePdf } from "../src/pdf/render.ts";

// ---------------------------------------------------------------------------
// Skip conditions
// ---------------------------------------------------------------------------

const BROWSER_CANDIDATES = [
  "C:\\Program Files (x86)\\Microsoft\\Edge\\Application\\msedge.exe",
  "C:\\Program Files\\Google\\Chrome\\Application\\chrome.exe",
];

const hasBrowser = BROWSER_CANDIDATES.some((p) => fs.existsSync(p));
const hasMailDir = fs.existsSync(mailDir);

const skipReason =
  !hasMailDir
    ? "mailDir not found"
    : !hasBrowser
    ? "no headless browser (Edge/Chrome) installed"
    : undefined;

const skipTest = skipReason !== undefined;

// ---------------------------------------------------------------------------
// Tests
// ---------------------------------------------------------------------------

describe("messagePdf", () => {
  test(
    "renders first message to a real PDF (>1000 bytes, starts with %PDF)",
    { skip: skipTest ? skipReason : false, timeout: 30_000 },
    async () => {
      const msgs = listMessages();
      assert.ok(msgs.length > 0, "no messages in corpus");

      const stem = msgs[0].stem;
      const pdfPath = await messagePdf(stem);

      // File must exist
      assert.ok(fs.existsSync(pdfPath), `PDF not found at ${pdfPath}`);

      // Must be larger than 1000 bytes
      const stat = fs.statSync(pdfPath);
      assert.ok(
        stat.size > 1000,
        `PDF too small: ${stat.size} bytes at ${pdfPath}`
      );

      // Must start with %PDF magic bytes
      const buf = Buffer.alloc(5);
      const fd = fs.openSync(pdfPath, "r");
      fs.readSync(fd, buf, 0, 5, 0);
      fs.closeSync(fd);
      const magic = buf.toString("ascii");
      assert.strictEqual(
        magic,
        "%PDF-",
        `PDF magic bytes wrong: "${magic}" at ${pdfPath}`
      );
    }
  );

  test("throws when stem does not exist in corpus", async () => {
    await assert.rejects(
      () => messagePdf("9999-99-99_9999_000000000000"),
      (err: unknown) => {
        assert.ok(err instanceof Error);
        return true;
      }
    );
  });
});
