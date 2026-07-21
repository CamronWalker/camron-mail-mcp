/**
 * index/search.ts — keyword, grep, semantic, and hybrid search over IndexEntry[]
 *
 * All functions are pure (no I/O) except hybrid() which calls embed().
 *
 * Types:
 *   Hit = { stem, subject, from_name, received, superhuman, snippet, score }
 *
 * Functions:
 *   keyword(entries, q, k)              → Hit[]
 *   grep(entries, pattern, opts)        → Hit[]
 *   semantic(entries, qVec, k)          → Hit[]
 *   hybrid(entries, q, k)               → Promise<Hit[]>
 */

import { embed, embeddingsAvailable } from "../embeddings/model.ts";
import type { IndexEntry } from "./store.ts";

// ---------------------------------------------------------------------------
// Hit type
// ---------------------------------------------------------------------------

export interface Hit {
  stem: string;
  subject: string;
  from_name: string;
  received: string;
  superhuman: string;
  snippet: string;
  score: number;
}

// ---------------------------------------------------------------------------
// Internal helpers
// ---------------------------------------------------------------------------

/**
 * Tokenize a query string into lower-case terms.
 * Splits on non-word characters; drops empty tokens.
 */
function tokenize(q: string): string[] {
  return q
    .toLowerCase()
    .split(/\W+/)
    .filter((t) => t.length > 0);
}

/**
 * Build a ~160-char snippet centred on the first occurrence of any token.
 */
function buildSnippet(body: string, tokens: string[]): string {
  if (!body) return "";

  const lowerBody = body.toLowerCase();
  let matchPos = -1;

  for (const tok of tokens) {
    const idx = lowerBody.indexOf(tok);
    if (idx !== -1) {
      matchPos = idx;
      break;
    }
  }

  const start = Math.max(0, matchPos === -1 ? 0 : matchPos - 60);
  const raw = body.slice(start, start + 160);

  return (start > 0 ? "…" : "") + raw + (start + 160 < body.length ? "…" : "");
}

function entryToHit(entry: IndexEntry, score: number, tokens: string[]): Hit {
  return {
    stem: entry.stem,
    subject: entry.subject,
    from_name: entry.from_name,
    received: entry.received,
    superhuman: entry.superhuman,
    snippet: buildSnippet(entry.body, tokens),
    score,
  };
}

function cosine(a: number[], b: number[]): number {
  let dot = 0;
  let normA = 0;
  let normB = 0;
  const len = Math.min(a.length, b.length);
  for (let i = 0; i < len; i++) {
    dot += a[i] * b[i];
    normA += a[i] * a[i];
    normB += b[i] * b[i];
  }
  const denom = Math.sqrt(normA) * Math.sqrt(normB);
  return denom === 0 ? 0 : dot / denom;
}

// ---------------------------------------------------------------------------
// keyword
// ---------------------------------------------------------------------------

/**
 * Term-frequency keyword search.
 * Subject tokens count ×3; body tokens count ×1.
 * Returns top-k hits sorted by descending score.
 */
export function keyword(entries: IndexEntry[], q: string, k: number): Hit[] {
  const tokens = tokenize(q);
  if (tokens.length === 0) return [];

  const scored: { entry: IndexEntry; score: number }[] = [];

  for (const entry of entries) {
    const subjectTokens = tokenize(entry.subject);
    const bodyTokens = tokenize(entry.body);

    let score = 0;
    for (const tok of tokens) {
      // Subject: count occurrences × 3
      for (const st of subjectTokens) {
        if (st === tok) score += 3;
      }
      // Body: count occurrences × 1
      for (const bt of bodyTokens) {
        if (bt === tok) score += 1;
      }
    }

    if (score > 0) {
      scored.push({ entry, score });
    }
  }

  scored.sort((a, b) => b.score - a.score);

  return scored
    .slice(0, k)
    .map(({ entry, score }) => entryToHit(entry, score, tokens));
}

// ---------------------------------------------------------------------------
// grep
// ---------------------------------------------------------------------------

/**
 * Literal or regex search over body + subject.
 * Regex mode: interprets pattern as a JS regex (case-insensitive by default).
 * Literal mode: simple case-insensitive substring match.
 */
export function grep(
  entries: IndexEntry[],
  pattern: string,
  opts: { regex?: boolean } = {}
): Hit[] {
  const hits: Hit[] = [];

  if (opts.regex) {
    let re: RegExp;
    try {
      re = new RegExp(pattern, "i");
    } catch {
      return [];
    }

    for (const entry of entries) {
      if (re.test(entry.body) || re.test(entry.subject)) {
        hits.push(entryToHit(entry, 1, []));
      }
    }
  } else {
    const lower = pattern.toLowerCase();
    for (const entry of entries) {
      if (
        entry.body.toLowerCase().includes(lower) ||
        entry.subject.toLowerCase().includes(lower)
      ) {
        hits.push(entryToHit(entry, 1, [lower]));
      }
    }
  }

  return hits;
}

// ---------------------------------------------------------------------------
// semantic
// ---------------------------------------------------------------------------

/**
 * Brute-force cosine similarity over all entries that have vectors.
 * qVec: the query embedding (Float32Array from embed()).
 */
export function semantic(
  entries: IndexEntry[],
  qVec: Float32Array,
  k: number
): Hit[] {
  const qArr = Array.from(qVec);
  const scored: { entry: IndexEntry; score: number }[] = [];

  for (const entry of entries) {
    if (!entry.vector) continue;
    const sim = cosine(qArr, entry.vector);
    scored.push({ entry, score: sim });
  }

  scored.sort((a, b) => b.score - a.score);

  return scored
    .slice(0, k)
    .map(({ entry, score }) => entryToHit(entry, score, []));
}

// ---------------------------------------------------------------------------
// hybrid (RRF)
// ---------------------------------------------------------------------------

/**
 * Reciprocal Rank Fusion of keyword + semantic results.
 *
 * RRF score: Σ 1 / (k0 + rank)  where k0=60, rank is 1-based position in
 * each ranked list.
 *
 * If embeddings are unavailable (no model or no entry vectors), falls back
 * to keyword results only.
 */
export async function hybrid(
  entries: IndexEntry[],
  q: string,
  k: number
): Promise<Hit[]> {
  const kwHits = keyword(entries, q, k * 2);

  const canEmbed = await embeddingsAvailable();
  const hasVectors = entries.some((e) => e.vector !== null);

  if (!canEmbed || !hasVectors) {
    return kwHits.slice(0, k);
  }

  let semHits: Hit[];
  try {
    const [qVec] = await embed([q]);
    semHits = semantic(entries, qVec, k * 2);
  } catch {
    return kwHits.slice(0, k);
  }

  // Build RRF score map keyed by stem
  const K0 = 60;
  const rrfMap = new Map<string, number>();

  kwHits.forEach((hit, idx) => {
    const prev = rrfMap.get(hit.stem) ?? 0;
    rrfMap.set(hit.stem, prev + 1 / (K0 + idx + 1));
  });

  semHits.forEach((hit, idx) => {
    const prev = rrfMap.get(hit.stem) ?? 0;
    rrfMap.set(hit.stem, prev + 1 / (K0 + idx + 1));
  });

  // Merge unique hits (prefer keyword hit for snippet; fall back to semantic)
  const hitByS = new Map<string, Hit>();
  for (const h of [...kwHits, ...semHits]) {
    if (!hitByS.has(h.stem)) hitByS.set(h.stem, h);
  }

  const ranked = Array.from(rrfMap.entries())
    .sort((a, b) => b[1] - a[1])
    .slice(0, k)
    .map(([stem, score]) => {
      const hit = hitByS.get(stem)!;
      return { ...hit, score };
    });

  return ranked;
}
