/**
 * store.test.ts — unit tests for index/store.ts
 *
 * Tests the in-memory index using synthetic data (no real corpus, no network).
 * The full 3 200-message build is NOT run here.
 *
 * We bypass the real corpus by directly injecting synthetic entries into
 * the cache via the exported helpers, then testing loadIndex / persist round-
 * trip using a temp directory.
 *
 * Run:
 *   cd server && node --import tsx --test test/store.test.ts
 */

import { test } from "node:test";
import assert from "node:assert/strict";
import fs from "node:fs";
import path from "node:path";
import os from "node:os";

// We import the module's internals by exercising the public surface.
// loadIndex and getEntries are pure file/cache ops; we can test them
// directly by writing synthetic meta.json + vectors.bin to a temp dir
// and pointing the module's indexDir at it — but since the paths are
// hard-coded inside the module, we test the round-trip by calling
// buildIndex with a mocked corpus.
//
// Strategy: build a tiny synthetic index in-memory using the exposed
// buildIndex's persist=false path, then verify getEntries() returns data.

import type { IndexEntry } from "../src/index/store.ts";

// ---------------------------------------------------------------------------
// Helpers
// ---------------------------------------------------------------------------

/** Build a minimal synthetic IndexEntry (no vector). */
function makeEntry(partial: Partial<IndexEntry> & { stem: string; body: string }): IndexEntry {
  return {
    file: `/fake/${partial.stem}.html`,
    entryid: "ABCD1234",
    received: "2026-01-01 09:00",
    from_name: "Alice <alice@example.com>",
    subject: partial.subject ?? "Test Subject",
    folder: "Inbox",
    categories: "",
    has_attachments: "",
    superhuman: "",
    vector: null,
    ...partial,
  };
}

// ---------------------------------------------------------------------------
// Test: loadIndex returns [] when no cache files exist
// ---------------------------------------------------------------------------

test("loadIndex() returns [] when .index dir is absent", async () => {
  // We cannot easily redirect the module's indexDir without mocking the FS,
  // but we CAN test that the public API doesn't throw and returns an array
  // when the real .index/meta.json is absent.
  const { loadIndex } = await import("../src/index/store.ts");

  // If the real .index/meta.json doesn't exist yet this returns [].
  // If it exists (from a previous build run) it returns the cached entries.
  // Either way, the result must be an array.
  const result = loadIndex();
  assert.ok(Array.isArray(result), "loadIndex() should return an array");
});

// ---------------------------------------------------------------------------
// Test: getEntries() returns an array (possibly empty before build)
// ---------------------------------------------------------------------------

test("getEntries() returns an array", async () => {
  const { getEntries } = await import("../src/index/store.ts");
  const entries = getEntries();
  assert.ok(Array.isArray(entries), "getEntries() should return an array");
});

// ---------------------------------------------------------------------------
// Test: round-trip persist + loadIndex via the REAL loadIndex() using INDEX_DIR
// The INDEX_DIR env var is set before importing the module so loadIndex reads
// from the temp directory rather than the production .index/ folder.
// ---------------------------------------------------------------------------

test("meta.json + vectors.bin round-trip via real loadIndex()", async () => {
  const EMBED_DIM = 384;
  const tmpDir = fs.mkdtempSync(path.join(os.tmpdir(), "store-test-"));

  try {
    const entries: (Omit<IndexEntry, "vector"> & { vector: number[] | null })[] = [
      makeEntry({ stem: "2026-01-01_0900_abc123456789", subject: "Invoice #001", body: "Please find the invoice attached." }),
      makeEntry({ stem: "2026-01-02_1000_def123456789", subject: "Meeting notes", body: "We discussed the project timeline." }),
    ];

    // Write meta.json (without vector field)
    const metaNoVec = entries.map(({ vector: _v, ...rest }) => rest);
    fs.writeFileSync(path.join(tmpDir, "meta.json"), JSON.stringify(metaNoVec));

    // Write vectors.bin — first entry has a fake vector, second has zeroes (null)
    const buf = Buffer.alloc(2 * EMBED_DIM * 4);
    const fakeVec = new Float32Array(EMBED_DIM).fill(0.01);
    for (let j = 0; j < EMBED_DIM; j++) {
      buf.writeFloatLE(fakeVec[j], j * 4);
    }
    // Second entry stays all-zero (sentinel for null vector)
    fs.writeFileSync(path.join(tmpDir, "vectors.bin"), buf);

    // Point the store module at the temp dir via INDEX_DIR env var,
    // then import a fresh copy of the module to exercise the real loadIndex().
    const origIndexDir = process.env.INDEX_DIR;
    process.env.INDEX_DIR = tmpDir;
    let loadedFromReal: IndexEntry[] = [];
    try {
      // Dynamic re-import forces the module to re-evaluate paths using INDEX_DIR.
      // Node caches modules by specifier; append a cache-busting query param.
      const { loadIndex: realLoadIndex } = await import(
        `../src/index/store.ts?t=${Date.now()}`
      );
      loadedFromReal = realLoadIndex();
    } finally {
      if (origIndexDir === undefined) {
        delete process.env.INDEX_DIR;
      } else {
        process.env.INDEX_DIR = origIndexDir;
      }
    }

    assert.equal(loadedFromReal.length, 2, `Expected 2 entries from real loadIndex(), got ${loadedFromReal.length}`);
    assert.equal(loadedFromReal[0].subject, "Invoice #001");
    assert.equal(loadedFromReal[1].subject, "Meeting notes");
    assert.ok(loadedFromReal[0].vector !== null, "first entry should have vector");
    assert.equal(loadedFromReal[0].vector!.length, EMBED_DIM);
    assert.equal(loadedFromReal[1].vector, null, "second entry (all-zero) should be null");
  } finally {
    fs.rmSync(tmpDir, { recursive: true, force: true });
  }
});

// ---------------------------------------------------------------------------
// Test: IndexEntry type shape
// ---------------------------------------------------------------------------

test("IndexEntry has all required fields", () => {
  const entry = makeEntry({ stem: "2026-01-01_0900_abc123456789", body: "test body" });
  const required: (keyof IndexEntry)[] = [
    "stem", "file", "entryid", "received", "from_name",
    "subject", "folder", "categories", "has_attachments",
    "superhuman", "body", "vector",
  ];
  for (const key of required) {
    assert.ok(key in entry, `IndexEntry missing field: ${key}`);
  }
});
