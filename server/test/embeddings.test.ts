/**
 * embeddings.test.ts — unit tests for embeddings/model.ts
 *
 * This test downloads the all-MiniLM-L6-v2 model on first run (~22 MB).
 * Allow up to 300 s total (model download + two inference calls).
 *
 * Run:
 *   cd server && node --import tsx --test test/embeddings.test.ts
 */

import { test } from "node:test";
import assert from "node:assert/strict";
import { embed, EMBED_DIM, embeddingsAvailable } from "../src/embeddings/model.ts";

test(
  "embeddingsAvailable() returns a boolean without throwing",
  { timeout: 300_000 },
  async () => {
    const avail = await embeddingsAvailable();
    assert.equal(typeof avail, "boolean");
  }
);

test(
  "embed() returns Float32Arrays of length 384",
  { timeout: 300_000 },
  async () => {
    const avail = await embeddingsAvailable();
    if (!avail) {
      // Skip the rest — model failed to load in this environment
      console.warn("Embeddings not available — skipping vector tests");
      return;
    }

    const [vec] = await embed(["hello world"]);
    assert.ok(vec instanceof Float32Array, "result should be Float32Array");
    assert.equal(vec.length, EMBED_DIM, `vector length should be ${EMBED_DIM}`);
  }
);

test(
  "similar sentences score higher cosine than dissimilar sentences",
  { timeout: 300_000 },
  async () => {
    const avail = await embeddingsAvailable();
    if (!avail) {
      console.warn("Embeddings not available — skipping cosine test");
      return;
    }

    const [vA, vB, vC] = await embed([
      "The cat sat on the mat",           // A — similar to B
      "A cat is resting on the carpet",   // B — similar to A
      "Interest rates rose sharply today", // C — dissimilar from A
    ]);

    function cosine(a: Float32Array, b: Float32Array): number {
      let dot = 0;
      let normA = 0;
      let normB = 0;
      for (let i = 0; i < a.length; i++) {
        dot += a[i] * b[i];
        normA += a[i] * a[i];
        normB += b[i] * b[i];
      }
      return dot / (Math.sqrt(normA) * Math.sqrt(normB));
    }

    const simAB = cosine(vA, vB); // should be high
    const simAC = cosine(vA, vC); // should be low

    console.log(`cosine(A,B)=${simAB.toFixed(4)} cosine(A,C)=${simAC.toFixed(4)}`);

    assert.ok(
      simAB > simAC,
      `Expected cosine(similar)=${simAB.toFixed(4)} > cosine(dissimilar)=${simAC.toFixed(4)}`
    );
  }
);
