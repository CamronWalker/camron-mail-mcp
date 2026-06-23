import { pipeline, env } from "@huggingface/transformers";
import { test } from "node:test";
import assert from "node:assert/strict";

test("all-MiniLM-L6-v2 embeddings produce 384-dim vectors", async (t) => {
  const t0 = Date.now();

  // Log cache/model dir so we can see where the model downloads to
  console.log("HF cache dir:", env.cacheDir);

  const extractor = await pipeline(
    "feature-extraction",
    "Xenova/all-MiniLM-L6-v2"
  );

  console.log("Pipeline loaded in", Date.now() - t0, "ms");

  // Try to surface backend info
  const backendInfo =
    extractor?.processor?.session?.handler?.backendName ??
    extractor?.model?.session?.handler?.backendName ??
    extractor?.model?.sessions?.["model"]?.handler?.backendName ??
    "unknown";
  console.log("Detected backend hint:", backendInfo);

  const t1 = Date.now();
  const result = await extractor(["hello world", "goodbye world"], {
    pooling: "mean",
    normalize: true,
  });
  const elapsed = Date.now() - t1;

  console.log("Inference elapsed:", elapsed, "ms");
  console.log("Result shape:", result?.dims ?? result?.size ?? "(no dims)");

  // result is a Tensor; data is a flat Float32Array
  const data = result.data ?? result;
  const numVecs = 2;
  const expectedDim = 384;

  assert.equal(
    data.length,
    numVecs * expectedDim,
    `Expected ${numVecs * expectedDim} floats, got ${data.length}`
  );

  // Spot-check each vector has the right slice length
  for (let i = 0; i < numVecs; i++) {
    const vec = Array.from(data.slice(i * expectedDim, (i + 1) * expectedDim));
    assert.equal(vec.length, expectedDim, `Vector ${i} has wrong length`);
    // With normalize:true, vectors should have unit norm ≈ 1.0
    const norm = Math.sqrt(vec.reduce((s, v) => s + v * v, 0));
    assert.ok(
      Math.abs(norm - 1.0) < 0.01,
      `Vector ${i} norm ${norm.toFixed(4)} is not ≈ 1.0`
    );
  }

  const totalMs = Date.now() - t0;
  console.log(`EMBEDDINGS WORK — total elapsed: ${totalMs} ms`);
  console.log(`Backend: ${backendInfo}`);
});
