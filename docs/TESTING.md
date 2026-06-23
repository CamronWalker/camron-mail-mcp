# Testing — Camron Mail MCP server (POC)

Date: 2026-06-22 · Branch: `feat/mcp-server` · Platform: Windows, classic Outlook running.

## Automated test suite

```
node --import tsx --test test/*.test.*   (from server/)
→ tests 117 · suites 13 · pass 117 · fail 0
```

Coverage by module:
- `parse` / `corpus` — WMETA parse, clean-text extraction (tags + base64 stripped), stem resolution, attachment listing, `_index.tsv` parse (run against the real ~3,200-message corpus).
- `embeddings` — transformers.js `all-MiniLM-L6-v2` loads (WASM backend) and returns 384-dim vectors; similar pair cosine 0.68 vs dissimilar 0.05.
- `index/store` + `index/search` — in-memory index build/persist; keyword, regex grep, brute-force cosine semantic, and reciprocal-rank-fusion hybrid.
- `outlook/bridge` — EntryID validation rejects injection (`"a & calc"`, `"../x"`); action fns refuse bad ids before spawning.
- `pdf` — `messagePdf` renders a real PDF (`%PDF` magic, ~2 s via headless Edge).
- `tools` + `integration` — all 15 tools register with correct `readOnlyHint`/`destructiveHint`; `get_message`/`search_mail` return real results; `complete_message` resolves the EntryID and calls the bridge exactly once.

## Live verification (manual, against the real mailbox)

**Embeddings:** model loads via WASM (onnxruntime-web), ~4.5 s cold load, ~12 ms/inference.

**PDF:** `messagePdf` on a real message produced a valid `%PDF` file via headless Edge.

**Archive / complete (the key capability) — reversible round-trip:**
1. Took a disposable automated message ("Discount Tire … Delay Analysis", SmartPM notification), moved it Archive → **Inbox** via COM to simulate an active message.
2. Ran the actual `mail-actions.vbs archive <entryId>` (the exact path `complete_message` calls) → returned **`OK`**.
3. Confirmed the message is back in the **Archive** folder (= Superhuman "Done").
4. Net-zero: restored to its original location.

Result: **archiving via Outlook COM works** — `complete_message` will mark a message Done in Superhuman without any Superhuman API.

## Notes / known limitations (POC)
- Semantic search degrades to keyword-only if the embedding model can't load.
- `open_in_outlook` opens the **desktop** client (COM `.Display`); an Outlook-**online** deep link is unsolved (needs the EWS/REST item id, only obtainable via a server call the work tenant blocks).
- Embeddings run on the WASM backend; adding `onnxruntime-node` would speed inference (optional).
