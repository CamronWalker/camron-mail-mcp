# Camron Mail MCP

A **local** copy of my Outlook mailbox + (soon) an MCP server over it — so AI can
search, read, PDF, and open my email **without Microsoft Graph** (which my work
tenant locks down). Everything runs on my own machine, like the scheduling plugin.

## Status

- ✅ **Sync engine** (`SyncAllMail.vbs`) — done.
- 📝 **MCP server** — scoped in [`docs/MCP-FEATURES.md`](docs/MCP-FEATURES.md), not built yet.

## How it works

```
Outlook (classic, COM) ──> SyncAllMail.vbs ──> Mail/   (gitignored, local only)
   hourly + on-demand                            ├─ <date>_<HHMM>_<subject>_<id>.html  one self-contained message
                                                 ├─ _attachments/<date>_<HHMM>_<id>/…  non-inline attachments
                                                 ├─ _index.tsv                metadata manifest
                                                 └─ _last-sync.txt            timestamp + counts
```

Each message is **one self-contained `.html`**, print-to-PDF ready:

- A machine-readable `<!--WMETA … -->` block at the top (used to rebuild `_index.tsv`).
- A visible header card: an **Open in Superhuman** link (`superhuman://` protocol —
  opens the app directly, no browser hand-off tab), then From / Sent / To / Cc /
  Subject. `From` and every `To`/`Cc` recipient are shown as `Name <smtp@email>`
  (real SMTP resolved even for Exchange senders). Below that, a bold **Attachments**
  heading and an indented `<ul>` of attachment filenames **exactly as attached**.
- The message's rich HTML body with embedded (`cid:`) images inlined as base64
  `data:` URIs (so it renders anywhere). Plain-text-only mail is wrapped in `<pre>`.

Filenames carry the subject for easy browsing:
`<date>_<HHMM>_<subject, sanitized & capped>_<id>.html`.

`Mail/` is **gitignored** — it's a disposable copy of the mailbox, never committed.

## Running it

| How | What it does |
|-----|--------------|
| **Hourly** | Windows Task Scheduler task `Westland - Sync All Mail (hourly)` runs `wscript //B SyncAllMail.vbs` (silent). |
| **On demand** | Double-click `SyncAllMail.vbs` (silent, shows a "done" popup) **or** `Sync Now.cmd` (console with progress). |
| **Repair** | `Repair Attachments.cmd` (or `cscript SyncAllMail.vbs /repair`) — re-open every synced message and backfill any attachments missing on disk. Idempotent. |
| **Test** | `cscript SyncAllMail.vbs "C:\some\temp" 1` — sync last 1 day to a throwaway folder. |
| **Migrate** | `cscript SyncAllMail.vbs /migrate` — convert legacy `<base>.txt` → `<base>.html`, then delete the `.txt`. |

**Attachments.** A file is treated as a real (saved) attachment unless it is *inline* —
i.e. hidden, or its `Content-ID` is actually referenced (`cid:…`) by the body. A
Content-ID alone doesn't make it inline (Exchange stamps CIDs on real PDFs/Office
docs too). Each sync also **self-heals**: already-synced messages are re-checked and
any attachment now missing on disk is backfilled (`SELF_HEAL` in the config).

It attaches to the **already-running classic Outlook** via COM (`GetObject`), so
Outlook must be open and logged in. New Outlook / web won't work (no COM model).

## Requirements

- Windows + classic Outlook desktop (Office 365 / 2016+).
- For PDF rendering (MCP, later): headless Edge or Chrome (already present on Win11).

## Layout

```
SyncAllMail.vbs     the sync engine
Sync Now.cmd        double-click launcher (console)
Repair Attachments.cmd  one-time attachment backfill (console)
docs/MCP-FEATURES.md MCP tool scope
Mail/               synced mail (gitignored)
sync.log            run history (gitignored)
```
