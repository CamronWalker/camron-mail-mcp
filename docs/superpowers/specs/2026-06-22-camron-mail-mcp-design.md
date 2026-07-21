# Camron Mail MCP — Local MCP Server Design

**Status:** approved-in-progress · **Date:** 2026-06-22 · **Goal:** functional proof of concept on a feature branch, PR'd to `main`.

## Problem & goal

Camron's work tenant locks Microsoft Graph, so AI can't reach his mail through normal cloud APIs. The hourly `SyncAllMail.vbs` already mirrors the mailbox to a local `Mail/` folder (one self-contained `.html` per message + `_index.tsv` + `_attachments/`). This project puts a **local MCP server** over that folder so Claude (Desktop) can search, read, PDF, open, and **complete (archive)** mail — entirely locally, no Graph.

Distribution: runs as a **local dev MCP connector** in Claude Desktop during development (per-tool run-permission selection comes from tool `annotations`); packaged as an `.mcpb` bundle later. Windows-only (classic Outlook COM).

## Architecture

```
Claude Desktop ──stdio──> Node MCP server (server/)
                              │ reads                         │ shells (child_process)
                              ▼                               ▼
   Mail/ corpus  ──►  index.sqlite (FTS5 + sqlite-vec)   Outlook COM via VBScript
   (.html, _index.tsv,        ▲                          (sync / archive / display)
    _attachments/)            │ embeddings
                       transformers.js (all-MiniLM-L6-v2, in-process)
                              │
                              ▼ headless Edge → PDF (get_pdf, record-package)
```

**Decision — COM bridge:** the Node server shells to VBScript for all Outlook COM actions (the language already proven in `SyncAllMail.vbs`); no native COM binding. A companion script `mail-actions.vbs` exposes `archive <entryId>` and `display <entryId>`; `sync_now` shells `SyncAllMail.vbs`.

## Components (each independently testable)

| Module | Responsibility | Depends on |
|--------|----------------|------------|
| `mail/parse.ts` | Read a message `.html`: parse `<!--WMETA-->`, extract clean body text (strip tags + `data:` blobs), list attachments from `_attachments/<stem>/`. | fs |
| `mail/corpus.ts` | Enumerate `Mail/`, map stems↔files, read `_index.tsv`, resolve a message by id (stem or EntryID). | parse |
| `index/db.ts` | SQLite schema (better-sqlite3): `messages` (metadata), `messages_fts` (FTS5), `messages_vec` (sqlite-vec, 384-dim). Incremental build keyed by filename + size. | corpus, embeddings |
| `index/search.ts` | `keyword(q)` (FTS5/grep), `semantic(q,k)` (vector KNN), `hybrid(q,k)` (reciprocal-rank fusion). | db, embeddings |
| `embeddings/model.ts` | Lazy-load transformers.js `all-MiniLM-L6-v2`; `embed(texts)→Float32`. Degrades to keyword-only if model load fails. | @huggingface/transformers |
| `outlook/bridge.ts` | child_process wrapper: `sync()`, `archive(id)`, `display(id)`. Validates id; surfaces VBScript exit/err. | mail-actions.vbs, SyncAllMail.vbs |
| `pdf/render.ts` | HTML→PDF via headless Edge/Chrome `--print-to-pdf`; `recordPackage(id)` merges message PDF + attachment PDFs/images (pdf-lib). | corpus |
| `tools/*.ts` | One file per tool; thin, validates input (zod), calls modules, returns MCP content. | all |
| `server.ts` | Build `McpServer`, register tools, stdio transport. | tools |

## Tools (all of `docs/MCP-FEATURES.md` + `complete_message`)

**Read-only** (`annotations.readOnlyHint: true`):
`search_mail` (hybrid kw+vector), `grep_mail` (literal/regex), `get_message` (clean text + metadata), `get_message_html` (path/raw), `get_pdf`, `get_record_package`, `list_attachments`, `get_attachment`, `get_thread` (group by conversation id), `list_recent` (filter `_index.tsv`), `sync_status` (read `_last-sync.txt`).

**Actions** (`readOnlyHint: false`):
`sync_now` (shell `SyncAllMail.vbs`), `open_in_superhuman` (launch `superhuman://` from stored conv link), `open_in_outlook` (COM `.Display` — desktop, since OWA online id is unsolved), `complete_message` (`destructiveHint: true` — COM move to Exchange **Archive** → Superhuman shows "Done").

Message identity across tools: a tool accepts the **stem** (`YYYY-MM-DD_HHMM_<id12>`, == `.html` basename minus subject) or the full **EntryID**; the corpus resolves either. COM actions require the full EntryID (read from the message's WMETA).

## Data flow

1. **Index build/refresh** (`reindex`, and lazily on first search): enumerate `Mail/*.html` → for each new/changed file, parse WMETA + clean text → upsert `messages`, `messages_fts`, embed text → `messages_vec`. Idempotent.
2. **search_mail**: embed query → vector KNN (k) ∪ FTS5 top-k → reciprocal-rank fusion → return ranked hits (subject, from, date, snippet, superhuman link, stem). `semantic:false` → keyword only.
3. **complete_message(id)**: resolve EntryID → `bridge.archive(id)` → VBScript `GetItemFromID(id).Move(Archive)`. Returns new location. (EntryID changes on move; next sync re-indexes under the new id.)

## Error handling
- Embedding model unavailable → log once, `search_mail` falls back to keyword; never crash.
- COM action failures (Outlook closed, id not found) → structured `isError` content with the VBScript stderr; no partial state.
- Path safety: all file reads confined to `Mail/`; ids sanitized before shelling (no arg injection).
- Index out of date → tools read live `_index.tsv`/files for correctness; the SQLite index is an accelerator, rebuildable any time.

## Testing (proves "tested as working")
- **Unit** (`node:test`): WMETA parse, clean-text extraction, rank fusion, id resolution, arg sanitization.
- **Integration** (read-only, real `Mail/`): each read tool returns sane results; search finds a known message; PDF renders > 0 bytes.
- **Action tools**: `complete_message` verified by a **safe round-trip** (archive a disposable message, confirm in Archive, move back) and via MCP Inspector; results captured in `docs/TESTING.md` in the PR.
- CI-free (local Windows + Outlook required); the PR documents the manual+automated run.

## Repo layout
```
server/            src/ (TS) , dist/ (bundled), package.json, tsconfig.json
  mail-actions.vbs companion COM action script
SyncAllMail.vbs    existing sync engine (unchanged)
docs/              MCP-FEATURES.md, TESTING.md, superpowers/specs/
Mail/              gitignored corpus
```
Bundle/runtime is committed config only; `node_modules/`, `Mail/`, `*.log` gitignored. Feature branch `feat/mcp-server` → PR to `main`.

## Out of scope (POC)
- `.mcpb` packaging/signing (dev local-connector first; pack is a follow-up).
- Attachment full-text extraction (index bodies only for now).
- OWA "online" deep link (unsolved; `open_in_outlook` opens the desktop client instead).
- Sending/replying (Superhuman + existing Zapier handle that).
