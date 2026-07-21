/**
 * embeddings/model.ts — local 384-dim sentence embeddings
 *
 * Uses @huggingface/transformers (Xenova/all-MiniLM-L6-v2, WASM backend).
 * Lazy singleton pipeline — loads once per process.
 *
 * Exports:
 *   EMBED_DIM = 384
 *   embed(texts): Promise<Float32Array[]>    — mean-pooled, L2-normalized
 *   embeddingsAvailable(): Promise<boolean>  — true if model loads; never throws
 */

import { pipeline } from "@huggingface/transformers";

export const EMBED_DIM = 384;

// ---------------------------------------------------------------------------
// Lazy singleton
// ---------------------------------------------------------------------------

type FeatureExtractionPipeline = Awaited<ReturnType<typeof pipeline>>;

let _pipe: FeatureExtractionPipeline | null = null;
let _available: boolean | null = null;
let _loading: Promise<void> | null = null;

async function loadPipeline(): Promise<void> {
  if (_loading) {
    await _loading;
    return;
  }

  let resolve!: () => void;
  _loading = new Promise<void>((res) => {
    resolve = res;
  });

  try {
    _pipe = await pipeline(
      "feature-extraction",
      "Xenova/all-MiniLM-L6-v2"
    );
    _available = true;
  } catch {
    _available = false;
    _pipe = null;
  } finally {
    resolve();
  }
}

// ---------------------------------------------------------------------------
// embeddingsAvailable
// ---------------------------------------------------------------------------

/**
 * Returns true if the model pipeline loads successfully.
 * Never throws — returns false on any failure.
 */
export async function embeddingsAvailable(): Promise<boolean> {
  if (_available !== null) return _available;
  await loadPipeline();
  return _available ?? false;
}

// ---------------------------------------------------------------------------
// embed
// ---------------------------------------------------------------------------

/**
 * Embed an array of texts.
 * Returns one Float32Array per input text, each of length EMBED_DIM (384).
 * Mean-pooled and L2-normalized via the pipeline's built-in options.
 *
 * Throws if the pipeline is unavailable — callers should check
 * embeddingsAvailable() first if they want graceful degradation.
 */
export async function embed(texts: string[]): Promise<Float32Array[]> {
  if (_pipe === null) {
    await loadPipeline();
  }

  if (!_pipe) {
    throw new Error("Embeddings pipeline is not available");
  }

  // pipeline returns a Tensor; passing pooling+normalize produces mean-pooled
  // L2-normalized vectors directly.
  const result = await (_pipe as any)(texts, {
    pooling: "mean",
    normalize: true,
  });

  // result.data is a flat Float32Array of shape [texts.length × EMBED_DIM]
  const flat: Float32Array = result.data;
  const out: Float32Array[] = [];

  for (let i = 0; i < texts.length; i++) {
    out.push(flat.slice(i * EMBED_DIM, (i + 1) * EMBED_DIM));
  }

  return out;
}
