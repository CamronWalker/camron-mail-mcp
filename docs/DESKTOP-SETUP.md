# Run as a Claude Desktop local connector

The server is a standard **stdio MCP server**. Add it to Claude Desktop as a local connector.

## 1. Install + (optionally) build

```powershell
cd "C:\Users\camron\code\Camron Mail MCP\server"
npm install
npm run build      # optional — bundles to dist/server.js
```

Requirements: Node ≥ 20 on PATH; classic Outlook desktop running (the action tools attach to it via COM). No C++ build tools needed — there are no native dependencies (SQLite was dropped in favor of an in-memory index; embeddings run on the WASM backend).

## 2. Register in `claude_desktop_config.json`

File location: `%APPDATA%\Claude\claude_desktop_config.json`.

**Dev (run the TypeScript source directly):**
```json
{
  "mcpServers": {
    "camron-mail": {
      "command": "node",
      "args": ["--import", "tsx", "C:\\Users\\camron\\code\\Camron Mail MCP\\server\\src\\server.ts"]
    }
  }
}
```

**Built (run the bundle):**
```json
{
  "mcpServers": {
    "camron-mail": {
      "command": "node",
      "args": ["C:\\Users\\camron\\code\\Camron Mail MCP\\server\\dist\\server.js"]
    }
  }
}
```

Optional env: `"env": { "MAIL_DIR": "C:\\...\\Camron Mail MCP\\Mail" }` to point at a different corpus (defaults to the repo's `Mail/`).

Restart Claude Desktop. The connector appears with its 15 tools.

## 3. Per-tool run permissions

Each tool declares `annotations`, which Claude Desktop uses for its run-permission UI:
- **Read-only** (`readOnlyHint: true`) — `search_mail`, `grep_mail`, `get_message`, `get_message_html`, `get_pdf`, `get_record_package`, `list_attachments`, `get_attachment`, `get_thread`, `list_recent`, `sync_status`.
- **Actions** (`readOnlyHint: false`) — `sync_now`, `open_in_superhuman`, `open_in_outlook`.
- **Destructive** (`destructiveHint: true`) — `complete_message` (archives the message → Superhuman "Done").

Set each tool's permission (allow / ask) in the connector's settings.

## 4. First run

On startup the server builds the in-memory index from `Mail/` in the background (first build embeds ~3,200 messages on the WASM backend — a few minutes; persisted to `server/.index/` so later starts are instant). Keyword search works immediately; semantic ranking becomes available once the index finishes.
