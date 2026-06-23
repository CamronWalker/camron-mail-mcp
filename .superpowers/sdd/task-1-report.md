# Task 1 Report — Project Scaffold + Smoke Test

**Date:** 2026-06-22  
**Branch:** feat/mcp-server  

## Files Created

- `server/package.json` — `"type":"module"`, scripts (dev/build/test), all required deps/devDeps
- `server/tsconfig.json` — ES2022, NodeNext module/moduleResolution, strict, outDir dist
- `server/src/paths.ts` — resolves `repoRoot` via `import.meta.url` (two levels up from `server/src`); exports `mailDir`, `vbsPath(name)`
- `server/src/server.ts` — `McpServer({name:"camron-mail-mcp",version:"0.1.0"})` + `ping` tool + `StdioServerTransport`
- `server/test/smoke.test.ts` — `node:test` asserting `mailDir.endsWith("Mail")`

## Files Modified

- `.gitignore` — added `server/dist/` and `server/node_modules/`

## npm install Outcome

**Command used:** `npm install --ignore-scripts` (inside `server/`)

**Result:** 190 packages installed successfully in ~8s.

### Native Dependency Details

| Package | Outcome | Notes |
|---|---|---|
| `better-sqlite3` | **FAILED native compile** (skipped with `--ignore-scripts`) | No prebuilt binary for Node v25.8.0 (not LTS). Requires Visual Studio "Desktop development with C++" workload, which is not installed. Will need either: (a) switch to Node LTS (v20/v22) where prebuilts exist, or (b) install VS Build Tools. |
| `sqlite-vec` | Likely same issue (native addon) | Not tested independently; `--ignore-scripts` bypassed. |
| `@huggingface/transformers` | Installed OK | Pure JS / WASM; no native compilation required. |

**Key concern:** The task-1 smoke test only imports `paths.ts` (no native deps), so `npm test` passes. Tasks 5+ (db.ts, embeddings) will fail at runtime until native deps compile. Resolution needed before Task 5.

**Recommended fix:** Install Node LTS v20 or v22 (e.g., via `nvm-windows`), which have prebuilt binaries for better-sqlite3 v9 and sqlite-vec.

## Test Output

```
> camron-mail-mcp@0.1.0 test
> node --import tsx --test test/**/*.test.ts

✔ mailDir points at a Mail folder (0.4295ms)
ℹ tests 1
ℹ suites 0
ℹ pass 1
ℹ fail 0
ℹ cancelled 0
ℹ skipped 0
ℹ todo 0
ℹ duration_ms 280.9148
```

**Result: 1/1 PASS**

## Inspector Command (for manual verification)

```
npx @modelcontextprotocol/inspector node --import tsx src/server.ts
```

Run from inside `server/`.

## Commit Hash

See git log — committed as the Task 1 scaffold commit on `feat/mcp-server`.

## Concerns

1. **Node v25.8.0 (non-LTS) — native deps won't compile.** `better-sqlite3` and `sqlite-vec` require C++ build tooling (`Visual Studio Desktop development with C++`). Neither is installed. Switch to Node LTS v20 or v22 before Task 5. The smoke test is unaffected (no native imports in paths.ts).
2. **1 moderate severity vulnerability** flagged by npm audit (from transitive deps). Not blocking for Task 1.
