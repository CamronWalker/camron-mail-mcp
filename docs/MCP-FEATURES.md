# Camron Mail MCP — Feature Scope (planning)

> Status: **planning only**. The sync engine (`SyncAllMail.vbs`) is being built now.
> The MCP server below is **not built yet** — this doc scopes the tools.

## Idea in one line

A **local** MCP server over a local copy of my mailbox, so AI can search, read,
PDF, and open my email **without Microsoft Graph** (work locks Graph). The hourly
`SyncAllMail.vbs` is the ingestion pipeline; the server only ever reads the synced
`Mail/` folder + a local index. Runs locally like the scheduling plugin (stdio).

## Architecture (decoupled)

```
Outlook (classic, COM) ──> SyncAllMail.vbs ──> Mail/  (one self-contained .html per msg,
   hourly + on-demand            │                    _attachments/<stem>/, _index.tsv)
                                 │
                                 ▼
                     index.sqlite  (FTS5 keyword  +  sqlite-vec embeddings)
                                 │
                                 ▼
                       MCP server (Node or Python, stdio)
                                 │
                    ┌────────────┼─────────────┐
                  search       get/pdf       open-in-*
```

- **No Graph.** Server reads files + SQLite only. Outlook is touched only by the
  `.vbs` (sync) and the "open in Outlook" tool (COM `GetItemFromID`).
- **PDF** via headless Edge/Chrome (already proven on the synced HTML).
- **Embeddings** local: `nomic-embed-text` via Ollama, or a small ONNX/
  sentence-transformers model. TBD (see open questions).

## Tools

| Tool | Purpose | Input | Output | Notes |
|------|---------|-------|--------|-------|
| `sync_now` | Run an on-demand incremental sync | `{}` | counts + last-sync time | Shells `cscript SyncAllMail.vbs`; returns new/skipped counts. |
| `search_mail` | Hybrid search | `{query, limit, semantic?, filters?}` | ranked hits (subject, from, date, snippet, superhuman link, id) | Combines FTS5 keyword **and** vector similarity; `semantic:false` = pure grep/keyword. |
| `grep_mail` | Literal/regex search | `{pattern, regex?, filters?}` | matching messages + line context | Fast exact search over bodies; complements semantic. |
| `get_message` | Read one message | `{id}` | text (base64 images stripped) + metadata | Cheap text for the model; not the heavy HTML. |
| `get_message_html` | Raw self-contained HTML | `{id}` | path or HTML | The print-ready artifact. |
| `get_pdf` | Render a message to PDF | `{id}` | PDF path | Headless browser on the message HTML. |
| `get_record_package` | Merge message **+ its attachments** into one PDF | `{id \| thread_id, include_attachments?}` | combined PDF path | The "record package": message PDF + each PDF/image attachment appended. |
| `list_attachments` | List a message's attachments | `{id}` | filenames + paths | From `_attachments/<stem>/`. |
| `get_attachment` | Fetch one attachment | `{id, filename}` | file path | — |
| `open_in_superhuman` | Open the thread in Superhuman | `{id}` | launches URL | Uses the `superhuman:` link already in each message. |
| `open_in_outlook` | Open the item in desktop Outlook | `{id}` | opens item | COM `GetItemFromID(entryid).Display`. |
| `get_thread` | All messages in a conversation | `{id \| thread_id}` | ordered list | Group by the conversation id (same one that builds the Superhuman link). |
| `list_recent` / `filter` | Browse the index | `{since?, from?, folder?, category?, has_attachments?}` | rows from `_index.tsv` | Cheap structured query, no body reads. |
| `sync_status` | Freshness | `{}` | last-sync time + counts | Reads `_last-sync.txt`. |

## Suggested additions (answering "anything I'm missing?")

- **`get_message` returning clean text** (not HTML) — essential so the model can
  actually read a hit after `search_mail` without ingesting megabytes of inline
  base64. (Listed above.)
- **`get_thread` / conversation grouping** — your work is thread-centric; one
  message is rarely the whole story. We already compute the conversation id.
- **`open_in_outlook`** — pairs with `open_in_superhuman`; sometimes you want the
  desktop client (reply, move, categorize).
- **Attachment text extraction for search** — index the *text inside* PDFs/docs so
  `search_mail` finds matches in attachments, not just bodies. (Bigger lift.)
- **`get_record_package` for a whole thread** — merge an entire conversation +
  all its attachments into one PDF (litigation/record style). Generalizes your
  "merge message with attachments" idea.
- **Incremental index update** — rebuild embeddings/FTS only for new `.html` after
  each sync, not the whole corpus.
- **`sync_status` / freshness guard** — tools warn if the data is stale.

## Probably out of scope (for now)

- Sending / replying (Superhuman + existing Zapier handle that).
- Writing back to Outlook beyond "open" (e.g., categorize) — possible later.
- Real-time push; hourly + on-demand sync is enough.

## Open questions

1. **Embedding model**: Ollama `nomic-embed-text` (easy, local, needs Ollama) vs a
   bundled ONNX model (no external dep) vs an API (probably not — privacy/lockdown).
2. **Server language**: Node (matches MCP ecosystem) vs Python (matches the ML
   tooling). Leaning Node for the MCP, shelling to a Python/ONNX embedder if needed.
3. **Index store**: single `index.sqlite` (FTS5 + sqlite-vec) — confirm.
4. **Record-package merging**: which PDF lib (pdf-lib / qpdf / Ghostscript) for
   appending attachment PDFs + converting image attachments.
5. **Scope of "open in Outlook"**: requires Outlook running; acceptable?
