/**
 * test/parse.test.ts — unit tests for mail/parse.ts
 *
 * Run: node --import tsx --test test/parse.test.ts
 */
import { test, describe } from "node:test";
import assert from "node:assert";
import { parseWMeta, extractText, messageStem } from "../src/mail/parse.ts";

// ---------------------------------------------------------------------------
// Shared fixture — a minimal but realistic message HTML
// ---------------------------------------------------------------------------
const FIXTURE_HTML = `<!DOCTYPE html>
<!--WMETA
received: 2026-06-22 14:45
from_name: Alice Builder <alice@example.com>
subject: RE: Wellington Schedule Update
folder: \\\\camron@westlandconstruction.com\\Archive
categories: Construction, ProjectA
has_attachments: Y
entryid: 00ABCDEF1234567890ABCDEF1234567890ABCDEF
superhuman: superhuman://camron@westlandconstruction.com/thread/ABC123
-->
<html>
<head>
<style type="text/css">
  body { font-family: Arial; }
  .header { color: red; }
</style>
<script>
  alert("should be stripped");
</script>
</head>
<body>
<div class="wmsg-header" style="font-family:Segoe UI">
  <table><tr><td>From:</td><td>Alice Builder</td></tr></table>
  <div class="nested">Nested content should also be stripped</div>
</div>
<p>Hello &amp; welcome to the &lt;project&gt; update.</p>
<p>The budget is &quot;on track&quot; &amp; morale is high.</p>
<img src="data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAAC0lEQVQI12NgAAIABQ==">
<p>See you tomorrow.</p>
</body>
</html>`;

// ---------------------------------------------------------------------------
// parseWMeta
// ---------------------------------------------------------------------------
describe("parseWMeta", () => {
  test("returns all 8 expected keys", () => {
    const meta = parseWMeta(FIXTURE_HTML);
    const expectedKeys = [
      "received",
      "from_name",
      "subject",
      "folder",
      "categories",
      "has_attachments",
      "entryid",
      "superhuman",
    ];
    for (const k of expectedKeys) {
      assert.ok(k in meta, `key "${k}" missing`);
    }
  });

  test("parses received correctly", () => {
    const meta = parseWMeta(FIXTURE_HTML);
    assert.strictEqual(meta.received, "2026-06-22 14:45");
  });

  test("parses from_name correctly", () => {
    const meta = parseWMeta(FIXTURE_HTML);
    assert.strictEqual(meta.from_name, "Alice Builder <alice@example.com>");
  });

  test("parses subject correctly", () => {
    const meta = parseWMeta(FIXTURE_HTML);
    assert.strictEqual(meta.subject, "RE: Wellington Schedule Update");
  });

  test("parses folder correctly", () => {
    const meta = parseWMeta(FIXTURE_HTML);
    assert.ok(meta.folder.includes("Archive"), `got: ${meta.folder}`);
  });

  test("parses categories correctly", () => {
    const meta = parseWMeta(FIXTURE_HTML);
    assert.strictEqual(meta.categories, "Construction, ProjectA");
  });

  test("parses has_attachments correctly", () => {
    const meta = parseWMeta(FIXTURE_HTML);
    assert.strictEqual(meta.has_attachments, "Y");
  });

  test("parses entryid correctly", () => {
    const meta = parseWMeta(FIXTURE_HTML);
    assert.strictEqual(meta.entryid, "00ABCDEF1234567890ABCDEF1234567890ABCDEF");
  });

  test("parses superhuman correctly", () => {
    const meta = parseWMeta(FIXTURE_HTML);
    assert.ok(
      meta.superhuman.startsWith("superhuman://"),
      `got: ${meta.superhuman}`
    );
  });

  test("returns empty strings for missing WMETA block", () => {
    const meta = parseWMeta("<html><body>No WMETA here</body></html>");
    assert.strictEqual(meta.received, "");
    assert.strictEqual(meta.entryid, "");
  });

  test("handles empty categories and has_attachments", () => {
    const html = `<!--WMETA
received: 2026-01-01 00:00
from_name: Test
subject: Test
folder: Inbox
categories:
has_attachments:
entryid: ABCD1234
superhuman: superhuman://x
-->`;
    const meta = parseWMeta(html);
    assert.strictEqual(meta.categories, "");
    assert.strictEqual(meta.has_attachments, "");
  });
});

// ---------------------------------------------------------------------------
// extractText
// ---------------------------------------------------------------------------
describe("extractText", () => {
  test("removes the WMETA comment block", () => {
    const text = extractText(FIXTURE_HTML);
    assert.ok(!text.includes("WMETA"), `WMETA still present: ${text.slice(0, 200)}`);
    assert.ok(!text.includes("entryid:"), `entryid still present`);
  });

  test("removes style blocks", () => {
    const text = extractText(FIXTURE_HTML);
    assert.ok(!text.includes("font-family"), `style not stripped`);
    assert.ok(!text.includes("body {"), `style block not stripped`);
  });

  test("removes script blocks", () => {
    const text = extractText(FIXTURE_HTML);
    assert.ok(!text.includes("alert"), `script not stripped`);
  });

  test("removes the wmsg-header div (including nested content)", () => {
    const text = extractText(FIXTURE_HTML);
    assert.ok(!text.includes("wmsg-header"), `wmsg-header still present`);
    assert.ok(
      !text.includes("Nested content should also be stripped"),
      `nested header content still present`
    );
  });

  test("strips data: URIs", () => {
    const text = extractText(FIXTURE_HTML);
    assert.ok(!text.includes("data:image"), `data: URI not stripped`);
    assert.ok(!text.includes("base64"), `base64 blob still present`);
    assert.ok(!text.includes("iVBOR"), `base64 data still present`);
  });

  test("decodes &amp; entities", () => {
    const text = extractText(FIXTURE_HTML);
    assert.ok(text.includes("Hello & welcome"), `&amp; not decoded: ${text}`);
  });

  test("decodes &lt; and &gt; entities", () => {
    const text = extractText(FIXTURE_HTML);
    assert.ok(text.includes("<project>"), `&lt;/&gt; not decoded`);
  });

  test("decodes &quot; entities", () => {
    const text = extractText(FIXTURE_HTML);
    assert.ok(text.includes('"on track"'), `&quot; not decoded`);
  });

  test("retains meaningful body words", () => {
    const text = extractText(FIXTURE_HTML);
    assert.ok(text.includes("See you tomorrow"), `body text missing`);
  });

  test("collapses whitespace to single spaces", () => {
    const text = extractText(FIXTURE_HTML);
    assert.ok(!/\s{2,}/.test(text), `multiple whitespace found`);
  });

  test("handles an inline data: URI in a src attribute before tag stripping", () => {
    const html = `<p>Before</p><img src="data:image/gif;base64,R0lGOD=="><p>After</p>`;
    const text = extractText(html);
    assert.ok(!text.includes("data:"), `data: not stripped: ${text}`);
    assert.ok(text.includes("Before"), `"Before" missing`);
    assert.ok(text.includes("After"), `"After" missing`);
  });
});

// ---------------------------------------------------------------------------
// messageStem
// ---------------------------------------------------------------------------
describe("messageStem", () => {
  test("derives stem from a standard filename", () => {
    // 2026-06-22_1645 = 15 chars; A231EFAA0000 = 12 chars
    const stem = messageStem("2026-06-22_1645_Wellington Schedule Update_A231EFAA0000.html");
    assert.strictEqual(stem, "2026-06-22_1645_A231EFAA0000");
  });

  test("works with the plan example", () => {
    // Plan says: 2026-06-22_1645_Subj_F0..0.html → 2026-06-22_1645_F0..0
    // Using a 12-char id ending to match F0..0 (example uses 12 chars)
    const stem = messageStem("2026-06-22_1645_Subj_F00000000000.html");
    assert.strictEqual(stem, "2026-06-22_1645_F00000000000");
  });

  test("works with real Mail/ filename patterns", () => {
    const stem = messageStem("2026-03-04_0203_News you might have missed_A231EFAA0000.html");
    assert.strictEqual(stem, "2026-03-04_0203_A231EFAA0000");
  });

  test("works without .html extension", () => {
    const stem = messageStem("2026-03-04_0203_Some Subject_A231EFAA0000");
    assert.strictEqual(stem, "2026-03-04_0203_A231EFAA0000");
  });

  test("strips directory path before computing stem", () => {
    const stem = messageStem("C:/Mail/2026-03-04_0203_Some Subject_A231EFAA0000.html");
    assert.strictEqual(stem, "2026-03-04_0203_A231EFAA0000");
  });

  test("handles backslash path separators (Windows)", () => {
    const stem = messageStem("C:\\Mail\\2026-03-04_0203_Some Subject_A231EFAA0000.html");
    assert.strictEqual(stem, "2026-03-04_0203_A231EFAA0000");
  });

  test("subject segment with underscores", () => {
    // Subject segment itself has underscores — only the last 12 chars matter
    const stem = messageStem("2026-04-15_0930_RE_FW_Big_Project_Update_B000CCDD1234.html");
    assert.strictEqual(stem, "2026-04-15_0930_B000CCDD1234");
  });
});
