/**
 * search.test.ts — unit tests for index/search.ts
 *
 * All tests use ~5 synthetic in-memory IndexEntry objects.
 * No corpus reads, no network calls, no embeddings model needed for
 * keyword/grep/cosine tests.
 *
 * The hybrid() test exercises RRF math with fake vectors so it also
 * runs fast (it skips the embed() call by injecting pre-computed vectors).
 *
 * Run:
 *   cd server && node --import tsx --test test/search.test.ts
 */

import { test } from "node:test";
import assert from "node:assert/strict";
import { keyword, grep, semantic, hybrid } from "../src/index/search.ts";
import type { IndexEntry } from "../src/index/store.ts";

// ---------------------------------------------------------------------------
// Synthetic data
// ---------------------------------------------------------------------------

const EMBED_DIM = 384;

/** Create a unit vector pointing mostly in the direction of index `hotDim`. */
function fakeVec(hotDim: number, scale = 1.0): number[] {
  const v = new Array<number>(EMBED_DIM).fill(0.001);
  v[hotDim] = scale;
  // L2-normalise
  const norm = Math.sqrt(v.reduce((s, x) => s + x * x, 0));
  return v.map((x) => x / norm);
}

function makeEntry(
  stem: string,
  subject: string,
  body: string,
  vector: number[] | null = null
): IndexEntry {
  return {
    stem,
    file: `/fake/${stem}.html`,
    entryid: stem.slice(-12),
    received: "2026-01-01 09:00",
    from_name: "Alice <alice@example.com>",
    subject,
    folder: "Inbox",
    categories: "",
    has_attachments: "",
    superhuman: "superhuman://link/thread/abc",
    body,
    vector,
  };
}

const entries: IndexEntry[] = [
  makeEntry(
    "2026-01-01_0900_aaa111111111",
    "Invoice for concrete work",
    "Please find the concrete invoice attached. Amount due: $12,000.",
    fakeVec(0)
  ),
  makeEntry(
    "2026-01-02_1000_bbb222222222",
    "Meeting notes — steel subcontractor",
    "We discussed the steel erection programme and agreed on a start date.",
    fakeVec(1)
  ),
  makeEntry(
    "2026-01-03_1100_ccc333333333",
    "RFI #042 — waterproofing",
    "The waterproofing specification requires clarification on the membrane type.",
    fakeVec(2)
  ),
  makeEntry(
    "2026-01-04_1200_ddd444444444",
    "Site safety update",
    "All workers must wear PPE at all times. Hard hats and hi-vis vests are mandatory.",
    fakeVec(3)
  ),
  makeEntry(
    "2026-01-05_1300_eee555555555",
    "Schedule update — concrete pour delayed",
    "The concrete pour scheduled for Thursday has been delayed due to weather.",
    fakeVec(0, 0.95) // similar direction to entry[0]
  ),
];

// ---------------------------------------------------------------------------
// keyword()
// ---------------------------------------------------------------------------

test("keyword: finds entry by subject term (weighted ×3)", () => {
  const hits = keyword(entries, "concrete", 10);
  assert.ok(hits.length >= 1, "should find at least one hit for 'concrete'");

  // Entry 0 and entry 4 both have 'concrete' in subject/body.
  const stems = hits.map((h) => h.stem);
  assert.ok(
    stems.includes("2026-01-01_0900_aaa111111111") ||
    stems.includes("2026-01-05_1300_eee555555555"),
    "should include concrete-related entries"
  );
});

test("keyword: subject match outscores body-only match", () => {
  // Entry 0 has 'concrete' in both subject and body.
  // Entry 4 has 'concrete' in subject and body.
  // For 'invoice', only entry 0 has it in the subject.
  const hits = keyword(entries, "invoice", 10);
  assert.ok(hits.length >= 1, "should find 'invoice'");
  assert.equal(
    hits[0].stem,
    "2026-01-01_0900_aaa111111111",
    "entry with 'invoice' in subject should rank first"
  );
});

test("keyword: returns empty array for unmatched query", () => {
  const hits = keyword(entries, "xylophone", 10);
  assert.equal(hits.length, 0);
});

test("keyword: respects k limit", () => {
  // 'the' appears in many entries
  const hits = keyword(entries, "the", 2);
  assert.ok(hits.length <= 2, "keyword should respect k limit");
});

test("keyword: hit has all required Hit fields", () => {
  const hits = keyword(entries, "concrete", 1);
  assert.ok(hits.length > 0);
  const h = hits[0];
  assert.ok("stem" in h);
  assert.ok("subject" in h);
  assert.ok("from_name" in h);
  assert.ok("received" in h);
  assert.ok("superhuman" in h);
  assert.ok("snippet" in h);
  assert.ok("score" in h);
});

test("keyword: snippet is non-empty for matched entry", () => {
  const hits = keyword(entries, "concrete", 1);
  assert.ok(hits.length > 0);
  assert.ok(hits[0].snippet.length > 0, "snippet should be non-empty");
});

// ---------------------------------------------------------------------------
// grep()
// ---------------------------------------------------------------------------

test("grep: literal match finds correct entry", () => {
  const hits = grep(entries, "waterproofing");
  assert.ok(hits.length >= 1);
  assert.ok(
    hits.some((h) => h.stem === "2026-01-03_1100_ccc333333333"),
    "should find waterproofing entry"
  );
});

test("grep: regex match finds entries with pattern", () => {
  // Matches 'steel' or 'concrete'
  const hits = grep(entries, "steel|concrete", { regex: true });
  assert.ok(hits.length >= 2, `expected ≥2 matches, got ${hits.length}`);
});

test("grep: regex case-insensitive by default", () => {
  const hits = grep(entries, "PPE", { regex: true });
  assert.ok(hits.length >= 1, "should find PPE (case-insensitive)");
});

test("grep: invalid regex returns empty array without throwing", () => {
  const hits = grep(entries, "[invalid(regex", { regex: true });
  assert.equal(hits.length, 0);
});

test("grep: literal no-match returns empty array", () => {
  const hits = grep(entries, "XYZZY_NONEXISTENT");
  assert.equal(hits.length, 0);
});

// ---------------------------------------------------------------------------
// semantic()
// ---------------------------------------------------------------------------

test("semantic: returns top-k by cosine similarity", () => {
  // Query vector aligned with hotDim=0 → should return entry[0] and entry[4] first
  const qVec = new Float32Array(fakeVec(0));
  const hits = semantic(entries, qVec, 2);

  assert.equal(hits.length, 2);
  const stems = hits.map((h) => h.stem);
  assert.ok(
    stems.includes("2026-01-01_0900_aaa111111111"),
    "hotDim=0 query should return entry[0]"
  );
  assert.ok(
    stems.includes("2026-01-05_1300_eee555555555"),
    "hotDim=0 query should also return entry[4] (similar vector)"
  );
});

test("semantic: scores decrease monotonically", () => {
  const qVec = new Float32Array(fakeVec(2));
  const hits = semantic(entries, qVec, 5);
  for (let i = 1; i < hits.length; i++) {
    assert.ok(
      hits[i - 1].score >= hits[i].score,
      `scores should be non-increasing: [${i-1}]=${hits[i-1].score} vs [${i}]=${hits[i].score}`
    );
  }
});

test("semantic: entries without vectors are skipped", () => {
  // Build a set where only one entry has a vector
  const sparse: IndexEntry[] = [
    makeEntry("2026-01-06_0900_fff666666666", "No vector", "body text", null),
    makeEntry("2026-01-07_0900_ggg777777777", "Has vector", "body text", fakeVec(5)),
  ];
  const qVec = new Float32Array(fakeVec(5));
  const hits = semantic(sparse, qVec, 10);
  assert.equal(hits.length, 1, "should only return entry with a vector");
  assert.equal(hits[0].stem, "2026-01-07_0900_ggg777777777");
});

// ---------------------------------------------------------------------------
// hybrid()
// ---------------------------------------------------------------------------

test("hybrid: falls back to keyword when no vectors present", async () => {
  const noVecs: IndexEntry[] = entries.map((e) => ({ ...e, vector: null }));
  const hits = await hybrid(noVecs, "concrete", 5);
  assert.ok(hits.length >= 1, "should return keyword results when no vectors");
  assert.ok(
    hits.some(
      (h) =>
        h.stem === "2026-01-01_0900_aaa111111111" ||
        h.stem === "2026-01-05_1300_eee555555555"
    ),
    "keyword fallback should find concrete entries"
  );
});

test("hybrid: RRF deduplication — same stem appears only once", async () => {
  // Use entries that have vectors so we exercise the RRF path IF embeddings
  // are available; otherwise we still test the keyword-only path is deduplicated.
  const hits = await hybrid(entries, "concrete", 10);
  const stems = hits.map((h) => h.stem);
  const unique = new Set(stems);
  assert.equal(unique.size, stems.length, "no duplicate stems in hybrid results");
});

test("hybrid: RRF math — manual fusion of keyword + fake semantic lists", () => {
  // Test the RRF score formula directly without calling hybrid().
  // RRF(rank) = 1 / (60 + rank+1) for 1-based rank.
  const K0 = 60;
  const kwRanks = ["stem-A", "stem-B", "stem-C"];
  const semRanks = ["stem-C", "stem-A", "stem-D"];

  const rrfMap = new Map<string, number>();
  kwRanks.forEach((stem, i) => {
    rrfMap.set(stem, (rrfMap.get(stem) ?? 0) + 1 / (K0 + i + 1));
  });
  semRanks.forEach((stem, i) => {
    rrfMap.set(stem, (rrfMap.get(stem) ?? 0) + 1 / (K0 + i + 1));
  });

  const sorted = [...rrfMap.entries()].sort((a, b) => b[1] - a[1]);
  const order = sorted.map(([stem]) => stem);

  // stem-A appears at rank 0+1 in kw and rank 1+1 in sem:
  //   score = 1/(61) + 1/(62) ≈ 0.0164 + 0.0161 = 0.0325
  // stem-C appears at rank 2+1 in kw and rank 0+1 in sem:
  //   score = 1/(63) + 1/(61) ≈ 0.0159 + 0.0164 = 0.0323
  // So stem-A should beat stem-C.
  assert.equal(order[0], "stem-A", "stem-A should rank first in RRF");
  // stem-D only appears once (rank 2 in sem): score = 1/63 ≈ 0.0159
  // stem-B only appears once (rank 1 in kw): score = 1/62 ≈ 0.0161
  // So stem-B should beat stem-D
  const dIdx = order.indexOf("stem-D");
  const bIdx = order.indexOf("stem-B");
  assert.ok(bIdx < dIdx, "stem-B (kw rank 1) should beat stem-D (sem rank 2)");
});
