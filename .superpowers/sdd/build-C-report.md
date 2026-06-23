# Build C Report — Tasks 7 & 8

**Date:** 2026-06-22
**Branch:** feat/mcp-server

---

## What was implemented

### Task 7 — `mail-actions.vbs` + `server/src/outlook/bridge.ts`

**`mail-actions.vbs`** (repo root, next to `SyncAllMail.vbs`):
- Args: `mode = WScript.Arguments(0)`, `id = WScript.Arguments(1)`
- Attaches to running Outlook via `GetObject(, "Outlook.Application")` (never starts a new instance)
- `archive` mode: iterates `mi.Parent.Store.GetRootFolder.Folders` for a subfolder whose `LCase(.Name) = "archive"`, then calls `mi.Move archiveFolder`; echoes `OK` or `ERR no Archive folder found in message store` + Quit 1
- `display` mode: calls `mi.Display`; echoes `OK` or `ERR …`
- Wrapped in `On Error Resume Next`; all errors echo `"ERR " & Err.Description` and quit with exit code 1
- COM pattern mirrors `SyncAllMail.vbs` exactly

**`server/src/outlook/bridge.ts`**:
- `validateEntryId(id)` — true only if `/^[A-Za-z0-9]+$/` AND length 20–512
- `syncNow()` — `execFile("cscript", ["//nologo", vbsPath("SyncAllMail")])` via promisified execFile (argv array, no string concat)
- `archive(entryId)` — calls `assertValidId` synchronously (throws before spawning on bad input), then `execFile("cscript", ["//nologo", vbsPath("mail-actions"), "archive", entryId])`; ok = stdout starts with "OK"
- `display(entryId)` — same pattern with "display"
- Uses `vbsPath` from `../paths.ts`

**`server/test/bridge.test.ts`** — 19 unit tests:
- validateEntryId: 14 tests (accept realistic hex ids of 20–512 chars; reject shell metachars, path traversal, empty, too-short, too-long, dots, semicolons, pipes, newlines)
- archive/display bad id: 5 tests — each asserts `rejects` with `Error: Invalid EntryID` without spawning a child process

### Task 8 — `server/src/pdf/render.ts`

**`messagePdf(stem)`**:
- Resolves stem → `.html` path via `listMessages()` from corpus
- Browser detection: checks Edge `C:\Program Files (x86)\Microsoft\Edge\Application\msedge.exe` first, Chrome fallback
- Spawns via `execFile(browser, ["--headless","--disable-gpu","--no-pdf-header-footer","--print-to-pdf=<out>","file:///<htmlpath>"])` — argv array, no concat
- Returns absolute temp PDF path

**`recordPackage(stem)`**:
- Calls `messagePdf`, then appends PDF attachments (copy pages via pdf-lib) and PNG/JPG attachments (embed as A4 pages via pdf-lib)
- If no appendable attachments exist, returns the message PDF directly
- Uses `attachmentsOf(stem)` from corpus; skips unreadable/corrupt files silently

**`server/test/pdf.test.ts`** — 2 tests:
- Integration: `messagePdf(firstStem)` produces a file >1000 bytes starting with `%PDF-` (confirmed live with Edge)
- Unit: throws for a non-existent stem (no browser needed)
- Skips gracefully if `mailDir` missing or no browser installed

---

## Test summary

```
tests 79  pass 79  fail 0  skipped 0
```

Files tested: `smoke`, `parse`, `corpus`, `bridge`, `pdf`

---

## messagePdf live result

Confirmed: `messagePdf("2026-03-04_0203_A231EFAA0000")` produced a real PDF using headless Edge in ~2.0 s. The output file starts with `%PDF-` and is well above the 1000-byte threshold.

---

## Concerns / Notes

- `syncNow` returns `{ code: 1 }` on error (not re-throws) to allow the MCP tool layer to inspect the result rather than catch. If task-layer callers prefer a throw, wrap at that layer.
- `recordPackage` with no PDF/image attachments returns the message PDF path unchanged (not a new merged file). This is intentional — avoids a no-op merge when there is nothing to append.
- Live archive action (mutates mailbox) is deferred to Task 12 verification per plan.
