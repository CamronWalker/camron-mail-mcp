# Task 1B Report — Dependency Fix & Embeddings De-risk

**Date:** 2026-06-22

---

## Job A — Dependency Cleanup

### Changes Made

Removed from `server/package.json`:
- `dependencies`: `better-sqlite3`, `sqlite-vec`
- `devDependencies`: `@types/better-sqlite3`

Retained:
- `dependencies`: `@modelcontextprotocol/sdk`, `@huggingface/transformers`, `pdf-lib`, `zod`
- `devDependencies`: `tsx`, `esbuild`, `typescript`, `@types/node`

### npm install result

```
removed 36 packages, and audited 155 packages in 709ms
39 packages are looking for funding
1 moderate severity vulnerability
```

**Clean.** No native postinstall failures. The moderate severity vulnerability is pre-existing in the remaining dependency tree (not introduced by this change). No warnings from `@huggingface/transformers` or onnxruntime during install.

---

## Job B — Embeddings De-risk

### Test file

`server/test/embed-derisk.test.mjs`

### Test execution

```
node --test --test-timeout=300000 test/embed-derisk.test.mjs
```

### Output

```
HF cache dir: ...\node_modules\@huggingface\transformers\.cache\
dtype not specified for "model". Using the default dtype (fp32) for this device (cpu).
Pipeline loaded in 4547 ms
Detected backend hint: unknown
Inference elapsed: 12 ms
Result shape: [ 2, 384 ]
EMBEDDINGS WORK — total elapsed: 4565 ms
Backend: unknown
✔ all-MiniLM-L6-v2 embeddings produce 384-dim vectors (4565.6235ms)
ℹ tests 1
ℹ pass 1
ℹ fail 0
ℹ duration_ms 4954.6558
```

### Result

| Metric | Value |
|--------|-------|
| Status | **WORKS** |
| Model | Xenova/all-MiniLM-L6-v2 |
| Vector dimensions | 384 ✓ |
| Normalization check | Passed (norm ≈ 1.0 for both vectors) |
| Backend | Unknown (ONNX runtime backend name not exposed on this version of @huggingface/transformers v3) |
| Pipeline load time | 4,547 ms (model was already cached) |
| Inference time | 12 ms |
| Total elapsed | 4,565 ms |

### Notes

- The backend introspection path used in the test (`handler.backendName`) returned `unknown` — this is expected on `@huggingface/transformers` v3.x where internal session paths changed. The runtime is CPU/ONNX (fp32) based on the dtype warning. To confirm WASM vs native onnxruntime, check `node_modules/onnxruntime-node` presence — if that package is installed, native is being used; otherwise WASM fallback. On this machine, `onnxruntime-node` is NOT in `node_modules` so the runtime is **WASM** (onnxruntime-web fallback).
- The model cache is located inside `node_modules` (`.cache/` subfolder). This will be re-downloaded on fresh installs unless the cache path is overridden via `env.cacheDir` or `HF_HOME`.
- **Recommendation**: Set `env.cacheDir` to a stable user-level path (e.g. `~/.cache/huggingface`) before creating the pipeline in production code to avoid re-downloading on every `npm ci`.

---

## Blockers

None. Embeddings work end-to-end. WASM backend is functional but slower than native onnxruntime. For production, consider adding `onnxruntime-node` as a dependency to get the native backend for faster inference.
