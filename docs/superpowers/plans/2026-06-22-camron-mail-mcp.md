# Camron Mail MCP Server — Implementation Plan

> **For agentic workers:** REQUIRED SUB-SKILL: Use superpowers:subagent-driven-development (recommended) or superpowers:executing-plans to implement this plan task-by-task. Steps use checkbox (`- [ ]`) syntax for tracking.

**Goal:** A local stdio MCP server over the `Mail/` corpus exposing all `docs/MCP-FEATURES.md` tools plus `complete_message` (archive), with hybrid keyword+vector search, runnable as a Claude Desktop local connector.

**Architecture:** Node/TypeScript MCP server. Reads the local `Mail/` folder (self-contained `.html` + `_index.tsv` + `_attachments/`). A SQLite index (better-sqlite3 + sqlite-vec) accelerates keyword (FTS5) and vector (transformers.js embeddings) search. Outlook actions (sync, archive, display) are performed by shelling to VBScript. PDF via headless Edge.

**Tech Stack:** Node ≥20, TypeScript, `@modelcontextprotocol/sdk`, `zod`, `better-sqlite3`, `sqlite-vec`, `@huggingface/transformers` (all-MiniLM-L6-v2, 384-dim), `pdf-lib`, `node:test`, `tsx` (dev), `esbuild` (bundle).

## Global Constraints

- Windows-only; requires classic Outlook running for COM action tools.
- Server root for the corpus: `process.env.MAIL_DIR` ?? `<repoRoot>/Mail`. Repo root = two levels up from `server/dist` or resolved from `import.meta`.
- All file reads MUST stay within `MAIL_DIR` (reject `..` / absolute escapes).
- EntryIDs/ids passed to shelled scripts MUST be validated `^[A-Za-z0-9_./:\-= ]+$`-style before use; never string-concat untrusted input into a shell line — pass as argv.
- Message identity: a **stem** = `YYYY-MM-DD_HHMM_<id12>` (the `.html` basename with the subject segment removed) OR a full **EntryID** (hex, from WMETA). COM actions need the full EntryID.
- Every tool sets `annotations`: reads → `{readOnlyHint:true}`; actions → `{readOnlyHint:false}`; `complete_message` also `{destructiveHint:true}`.
- `node_modules/`, `Mail/`, `*.log`, `dist/` stay gitignored. Commit messages end with the repo's Co-Authored-By/Claude-Session trailers.
- WMETA block format (already produced by `SyncAllMail.vbs`), found in `<!--WMETA … -->` at the top of each `.html`:
  ```
  received: YYYY-MM-DD HH:MM
  from_name: Name <smtp>
  subject: ...
  folder: ...
  categories: ...
  has_attachments: Y|<empty>
  entryid: <hex>
  superhuman: superhuman://.../thread/...
  ```

---

### Task 1: Project scaffold + smoke test

**Files:**
- Create: `server/package.json`, `server/tsconfig.json`, `server/src/server.ts`, `server/src/paths.ts`, `server/test/smoke.test.ts`
- Modify: `.gitignore` (add `server/dist/`, `server/node_modules/`)

**Interfaces:**
- Produces: `paths.repoRoot: string`, `paths.mailDir: string`, `paths.vbsPath(name:string): string` (resolves `<repoRoot>/<name>.vbs`).

- [ ] **Step 1: Write `server/package.json`** with `"type":"module"`, scripts `dev` (`tsx src/server.ts`), `build` (`esbuild src/server.ts --bundle --platform=node --format=esm --outfile=dist/server.js --packages=external`), `test` (`node --import tsx --test test/**/*.test.ts`); deps listed in Tech Stack; devDeps `tsx`, `esbuild`, `@types/node`, `typescript`.
- [ ] **Step 2: Write `tsconfig.json`** (target ES2022, module NodeNext, moduleResolution NodeNext, strict, `outDir dist`).
- [ ] **Step 3: Write `src/paths.ts`** resolving repoRoot via `fileURLToPath(import.meta.url)` → up to repo root; export `mailDir`, `vbsPath`.
- [ ] **Step 4: Write failing `test/smoke.test.ts`**:
  ```ts
  import { test } from "node:test"; import assert from "node:assert";
  import { mailDir } from "../src/paths.ts";
  test("mailDir points at a Mail folder", () => { assert.ok(mailDir.endsWith("Mail")); });
  ```
- [ ] **Step 5: `npm install`** in `server/`, run `npm test` → expect PASS.
- [ ] **Step 6: Minimal `src/server.ts`** that constructs `new McpServer({name:"camron-mail-mcp",version:"0.1.0"})` and connects `StdioServerTransport`; register a trivial `ping` tool returning `"pong"`.
- [ ] **Step 7: Smoke via inspector** `npx @modelcontextprotocol/inspector node --import tsx src/server.ts` (manual; document the command). Commit.

---

### Task 2: `mail/parse.ts` — message parsing

**Files:** Create `server/src/mail/parse.ts`, `server/test/parse.test.ts`. Test fixture: a small inline HTML string mimicking the WMETA + body.

**Interfaces:**
- Produces:
  - `parseWMeta(html:string): Record<string,string>` — keys: received, from_name, subject, folder, categories, has_attachments, entryid, superhuman.
  - `extractText(html:string): string` — strip `<style>/<script>`, all tags, **drop `data:` URIs**, collapse whitespace, decode basic entities; returns clean body text (header card excluded — strip the `<!--WMETA-->` comment and the `wmsg-header` div first).
  - `messageStem(filename:string): string` — `2026-06-22_1645_Subj_F0..0.html` → `2026-06-22_1645_F0..0` (first 15 chars + "_" + last-12-before-ext).

- [ ] **Step 1: Failing tests** for all three (WMETA returns the 8 keys; extractText strips a `data:image/png;base64,AAA…` and tags, keeps words; messageStem computes correctly).
- [ ] **Step 2: Run → FAIL.**
- [ ] **Step 3: Implement** with regex: WMETA via `/<!--WMETA([\s\S]*?)-->/` then split lines on first `:`; extractText via remove `<!--WMETA…-->`, remove `<div class="wmsg-header"…>…first matching close`, remove `<style…>…</style>`/`<script>`, replace `<[^>]+>` with " ", remove `data:[^"')\s]+`, `decodeEntities` (`&amp;&lt;&gt;&quot;&#39;&nbsp;`), collapse spaces.
- [ ] **Step 4: Run → PASS.**
- [ ] **Step 5: Commit.**

---

### Task 3: `mail/corpus.ts` — corpus access

**Files:** Create `server/src/mail/corpus.ts`, `server/test/corpus.test.ts` (integration: runs against real `mailDir`; skip with `test.skip` if folder missing).

**Interfaces:**
- Consumes: parse.ts, paths.ts.
- Produces:
  - `listMessages(): {file:string, stem:string}[]` (all `*.html`, excluding `_`-prefixed and `_legacy-import/`).
  - `readMessage(idOrStem:string): {file, stem, meta:Record<string,string>, html:string, text:string} | null` — resolves by stem, by `.html` filename, or by matching WMETA `entryid`.
  - `entryIdOf(idOrStem:string): string|null`.
  - `attachmentsOf(stem:string): {name:string, path:string}[]` (files under `_attachments/<stem>/`).
  - `readIndexTsv(): {filename,received,from_name,subject,folder,categories,has_attachments,superhuman}[]`.
  - `lastSync(): string` (contents of `_last-sync.txt`).

- [ ] **Step 1: Failing tests** — `listMessages().length > 0`; `readIndexTsv()[0]` has a `subject`; `readMessage(firstStem)` returns meta with an `entryid`; `attachmentsOf` returns array.
- [ ] **Step 2: Run → FAIL.** **Step 3: Implement** (fs readdir/readFile; build an in-memory map stem→file and entryid→file lazily, cached). **Step 4: Run → PASS.** **Step 5: Commit.**

---

### Task 4: `embeddings/model.ts` — local embeddings

**Files:** Create `server/src/embeddings/model.ts`, `server/test/embeddings.test.ts`.

**Interfaces:**
- Produces:
  - `embed(texts:string[]): Promise<Float32Array[]>` — 384-dim, mean-pooled, L2-normalized.
  - `EMBED_DIM = 384`.
  - `embeddingsAvailable(): Promise<boolean>` — true if the model loads.

- [ ] **Step 1: Failing test** — `const [v] = await embed(["hello world"]); assert.equal(v.length, 384);` and two similar sentences have higher cosine than two dissimilar (compute cosine inline).
- [ ] **Step 2: Run → FAIL.**
- [ ] **Step 3: Implement** with `@huggingface/transformers`: lazy singleton `pipeline("feature-extraction","Xenova/all-MiniLM-L6-v2")`; `embed` calls it with `{pooling:"mean", normalize:true}`, returns `.tolist()`→Float32Array. Wrap load in try/catch; `embeddingsAvailable` resolves false on failure (so search can degrade).
- [ ] **Step 4: Run → PASS** (first run downloads the model to cache; allow a long timeout `{timeout:120000}`).
- [ ] **Step 5: Commit.**

---

### Task 5: `index/db.ts` — SQLite index + incremental build

**Files:** Create `server/src/index/db.ts`, `server/test/db.test.ts` (uses a temp db file + 2 fake message rows).

**Interfaces:**
- Consumes: corpus.ts, embeddings/model.ts, parse.ts.
- Produces:
  - `openDb(path?:string): DB` (default `<repoRoot>/server/index.sqlite`). Loads sqlite-vec extension.
  - `ensureSchema(db)`: tables `messages(stem PK, file, entryid, received, from_name, subject, folder, categories, has_attachments, superhuman, size)`, FTS5 `messages_fts(stem UNINDEXED, subject, from_name, body)`, vec0 `messages_vec(stem TEXT PRIMARY KEY, embedding float[384])`.
  - `reindex(db, {onProgress?}): Promise<{added:number, total:number}>` — for each corpus message whose (stem,size) isn't current: upsert messages + fts; if embeddings available, embed `subject + "\n" + body` and upsert vec. Idempotent.
  - `rowFor(db, stem): MessageRow | undefined`.

- [ ] **Step 1: Failing tests** — `ensureSchema` then insert 2 rows, FTS query finds one by a body word; vec table accepts a 384-vector and KNN returns it.
- [ ] **Step 2: Run → FAIL.** **Step 3: Implement** (better-sqlite3; `sqlite-vec` `load(db)`; prepared upserts; chunk embedding calls). **Step 4: Run → PASS.** **Step 5: Commit.**

---

### Task 6: `index/search.ts` — keyword / semantic / hybrid

**Files:** Create `server/src/index/search.ts`, `server/test/search.test.ts`.

**Interfaces:**
- Consumes: db.ts, embeddings/model.ts.
- Produces:
  - `keyword(db, q, k): Hit[]` (FTS5 `MATCH`, bm25 order). `Hit = {stem, subject, from_name, received, superhuman, snippet, score}`.
  - `semantic(db, q, k): Promise<Hit[]>` (embed q → `messages_vec` KNN cosine).
  - `hybrid(db, q, k): Promise<Hit[]>` — reciprocal-rank fusion (k0=60) of keyword+semantic; dedupe by stem; if embeddings unavailable, returns keyword only.
  - `grep(db, pattern, {regex:boolean}): Hit[]` — literal/regex over `messages_fts.body` (regex via JS over candidate rows).

- [ ] **Step 1: Failing tests** (seed 3 rows): keyword finds exact term; hybrid returns fused order; grep regex matches.
- [ ] **Step 2: Run → FAIL.** **Step 3: Implement** RRF: `score[stem] += 1/(60+rank)` across both lists. **Step 4: Run → PASS.** **Step 5: Commit.**

---

### Task 7: `outlook/bridge.ts` + `mail-actions.vbs` — COM actions

**Files:** Create `server/src/outlook/bridge.ts`, `mail-actions.vbs` (repo root), `server/test/bridge.test.ts` (unit-tests arg validation only; live COM tested in Task 12).

**Interfaces:**
- Produces:
  - `syncNow(): Promise<{stdout:string, code:number}>` — `cscript //nologo SyncAllMail.vbs`.
  - `archive(entryId): Promise<{ok:boolean, message:string}>` — `cscript //nologo mail-actions.vbs archive <entryId>`.
  - `display(entryId): Promise<{ok:boolean}>` — `… mail-actions.vbs display <entryId>`.
  - `validateEntryId(id): boolean` (throws on bad input).

- [ ] **Step 1: `mail-actions.vbs`** — `Set ns = GetObject(,"Outlook.Application").GetNamespace("MAPI")`; `mode=WScript.Arguments(0)`, `id=WScript.Arguments(1)`; `Set mi = ns.GetItemFromID(id)`; for `archive`: find Archive folder (iterate `mi.Parent` store root subfolders for name "archive"; fallback `ns.GetDefaultFolder(6).Parent`), `mi.Move archiveFolder`, echo "OK <newEntryId?>"; for `display`: `mi.Display`. `On Error` → echo "ERR <desc>" + `WScript.Quit 1`.
- [ ] **Step 2: Failing test** — `validateEntryId("00ABCD")===true`, `validateEntryId("a & calc")===false`; `archive` rejects bad id without spawning.
- [ ] **Step 3: Run → FAIL.** **Step 4: Implement** bridge with `execFile("cscript",["//nologo",vbsPath(...),mode,id])` (argv array = no injection). **Step 5: Run → PASS.** **Step 6: Commit.**

---

### Task 8: `pdf/render.ts` — HTML→PDF + record package

**Files:** Create `server/src/pdf/render.ts`, `server/test/pdf.test.ts`.

**Interfaces:**
- Consumes: corpus.ts, pdf-lib.
- Produces:
  - `messagePdf(stem): Promise<string>` — render the message `.html` to a temp PDF via headless Edge/Chrome `--headless --print-to-pdf`; return path. Browser path: Edge `C:\Program Files (x86)\Microsoft\Edge\Application\msedge.exe` then Chrome fallback.
  - `recordPackage(stem): Promise<string>` — messagePdf + append each attachment that is PDF (merge via pdf-lib) or image (embed as a page); return merged PDF path.

- [ ] **Step 1: Failing test** — `messagePdf(firstStem)` returns a path to a file > 1000 bytes starting with `%PDF`.
- [ ] **Step 2: Run → FAIL.** **Step 3: Implement.** **Step 4: Run → PASS.** **Step 5: Commit.**

---

### Task 9: Read-only tools

**Files:** Create `server/src/tools/read.ts` (registers all read tools), `server/test/tools-read.test.ts`. Each tool = `server.registerTool(name,{description,inputSchema,annotations:{readOnlyHint:true}}, handler)`.

**Interfaces:**
- Consumes: corpus, search, db, pdf, paths.
- Produces: `registerReadTools(server, db)`.
- Tools (input → output text/JSON):
  - `search_mail {query, limit=10, semantic=true}` → hybrid/keyword Hits.
  - `grep_mail {pattern, regex=false, limit=20}` → Hits.
  - `get_message {id}` → `{meta, text}` (clean text, base64 stripped).
  - `get_message_html {id}` → `{path}`.
  - `get_pdf {id}` → `{path}`.
  - `get_record_package {id}` → `{path}`.
  - `list_attachments {id}` → attachments array.
  - `get_attachment {id, filename}` → `{path}`.
  - `get_thread {id}` → messages sharing the conversation id (derive from `superhuman` link's thread id; group via index).
  - `list_recent {since?, from?, limit=20}` → filtered `_index.tsv` rows.
  - `sync_status {}` → `{lastSync, messageCount}`.

- [ ] **Step 1: Failing test** — call the registered `get_message` handler for a known stem → returns text containing a known word; `search_mail` for a known subject term returns ≥1 hit.
- [ ] **Step 2: Run → FAIL.** **Step 3: Implement** (a small `callTool` test harness that invokes handlers directly). **Step 4: Run → PASS.** **Step 5: Commit.**

---

### Task 10: Action tools

**Files:** Create `server/src/tools/actions.ts`, `server/test/tools-actions.test.ts` (mock the bridge — assert it's called with the resolved EntryID; live COM in Task 12).

**Interfaces:**
- Consumes: bridge, corpus, paths.
- Produces: `registerActionTools(server, {bridge})` (bridge injectable for testing).
- Tools:
  - `sync_now {}` → runs `bridge.syncNow()`, returns counts line.
  - `open_in_superhuman {id}` → `start "" "<superhuman://…>"` (the stored link); returns ok.
  - `open_in_outlook {id}` → `bridge.display(entryId)`.
  - `complete_message {id}` (`destructiveHint:true`) → resolve EntryID via corpus → `bridge.archive(entryId)`; return new location/ok.

- [ ] **Step 1: Failing test** — `complete_message` with a fake corpus+bridge resolves the right EntryID and calls `bridge.archive` once with it; rejects unknown id.
- [ ] **Step 2: Run → FAIL.** **Step 3: Implement** (inject bridge; default real bridge in server.ts). **Step 4: Run → PASS.** **Step 5: Commit.**

---

### Task 11: Server wiring + Desktop config + integration

**Files:** Modify `server/src/server.ts`; create `docs/DESKTOP-SETUP.md`, `server/test/integration.test.ts`.

- [ ] **Step 1:** Wire `openDb`+`ensureSchema`, kick `reindex` in the background on startup (non-blocking; tools call `reindex` lazily if empty), `registerReadTools`, `registerActionTools`. Remove the `ping` placeholder.
- [ ] **Step 2: Integration test** — start the server module in-process, list tools, assert all ~15 names present with correct `readOnlyHint`/`destructiveHint`.
- [ ] **Step 3: Run → PASS.**
- [ ] **Step 4: `docs/DESKTOP-SETUP.md`** — how to add as a Claude Desktop local connector (`claude_desktop_config.json` `mcpServers` entry: `command: node`, `args:[".../server/dist/server.js"]` or tsx dev), note per-tool permission selection appears from annotations.
- [ ] **Step 5: Commit.**

---

### Task 12: Live verification + docs + PR

**Files:** Create `docs/TESTING.md`; update `README.md` (server section).

- [ ] **Step 1:** `npm run build`; run full `npm test` → all green; capture output.
- [ ] **Step 2: MCP Inspector** live smoke: `search_mail`, `get_message`, `get_pdf` against real Mail/. Record results in `docs/TESTING.md`.
- [ ] **Step 3: Action round-trip** — pick a disposable message; `complete_message` it; confirm it moved to Archive (via a follow-up `cscript mail-actions.vbs …` check or Outlook); then move it back to Inbox. Record in `docs/TESTING.md`. (Skip only if no safe disposable message; note why.)
- [ ] **Step 4: README** server section (install, dev, build, Desktop setup link, tool list).
- [ ] **Step 5: Commit; push branch; open PR** to `main` with summary + `docs/TESTING.md` results.

---

## Self-Review

- **Spec coverage:** every `docs/MCP-FEATURES.md` tool maps to Task 9/10; `complete_message` (Task 10); embeddings (Task 4–6); COM bridge incl. archive (Task 7,10,12); PDF/record-package (Task 8,9); permissions/annotations (Task 9–11); Desktop local-connector (Task 11). ✓
- **Placeholders:** none — interfaces + tests specified per task.
- **Type consistency:** `Hit`, `MessageRow`, `embed`, `reindex`, `bridge.archive/display/syncNow`, `messageStem`/stem used consistently across tasks. ✓
- **Open risk:** sqlite-vec + better-sqlite3 native load on Windows, and transformers.js model download — both validated in Tasks 4–5 before tools depend on them; search degrades to keyword if embeddings fail (Task 6).
