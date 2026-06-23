/**
 * tools/read.ts — read-only MCP tools for the Camron Mail corpus
 *
 * Exports:
 *   buildReadHandlers(deps)   — returns {[toolName]: handler} map (used in tests)
 *   registerReadTools(server, deps) — registers all tools on a McpServer instance
 */

import { z } from "zod";
import type { McpServer } from "@modelcontextprotocol/sdk/server/mcp.js";

// ---------------------------------------------------------------------------
// Deps type
// ---------------------------------------------------------------------------

import type * as corpus from "../mail/corpus.ts";
import type { keyword, grep, hybrid } from "../index/search.ts";
import type { ensureIndex, getEntries } from "../index/store.ts";
import type { messagePdf, recordPackage } from "../pdf/render.ts";

export interface ReadDeps {
  corpus: typeof import("../mail/corpus.ts");
  search: {
    keyword: typeof keyword;
    grep: typeof grep;
    hybrid: typeof hybrid;
  };
  store: {
    ensureIndex: typeof ensureIndex;
    getEntries: typeof getEntries;
  };
  pdf: {
    messagePdf: typeof messagePdf;
    recordPackage: typeof recordPackage;
  };
}

// ---------------------------------------------------------------------------
// Handler return type helpers
// ---------------------------------------------------------------------------

type ToolResult = {
  content: Array<{ type: "text"; text: string }>;
  isError?: true;
};

function ok(value: unknown): ToolResult {
  return { content: [{ type: "text", text: JSON.stringify(value) }] };
}

function err(message: string): ToolResult {
  return {
    content: [{ type: "text", text: `Error: ${message}` }],
    isError: true,
  };
}

// ---------------------------------------------------------------------------
// buildReadHandlers
// ---------------------------------------------------------------------------

/**
 * Build a map of { toolName: handler } for all read-only tools.
 * Used directly in tests and consumed by registerReadTools.
 */
export function buildReadHandlers(
  deps: ReadDeps
): Record<string, (args: Record<string, unknown>) => Promise<ToolResult>> {
  const { corpus, search, store, pdf } = deps;

  // ---- search_mail -------------------------------------------------------

  async function search_mail(args: Record<string, unknown>): Promise<ToolResult> {
    try {
      const query = args.query as string;
      const limit = (args.limit as number) ?? 10;
      const semantic = (args.semantic as boolean) ?? true;

      const entries = await store.ensureIndex();
      let hits;
      if (semantic) {
        hits = await search.hybrid(entries, query, limit);
      } else {
        hits = search.keyword(entries, query, limit);
      }
      return ok(hits);
    } catch (e) {
      return err(e instanceof Error ? e.message : String(e));
    }
  }

  // ---- grep_mail ---------------------------------------------------------

  async function grep_mail(args: Record<string, unknown>): Promise<ToolResult> {
    try {
      const pattern = args.pattern as string;
      const regex = (args.regex as boolean) ?? false;
      const limit = (args.limit as number) ?? 20;

      const entries = await store.ensureIndex();
      const hits = search.grep(entries, pattern, { regex }).slice(0, limit);
      return ok(hits);
    } catch (e) {
      return err(e instanceof Error ? e.message : String(e));
    }
  }

  // ---- get_message -------------------------------------------------------

  async function get_message(args: Record<string, unknown>): Promise<ToolResult> {
    try {
      const id = args.id as string;
      const msg = corpus.readMessage(id);
      if (!msg) return err(`Message not found: ${id}`);
      return ok({ meta: msg.meta, text: msg.text });
    } catch (e) {
      return err(e instanceof Error ? e.message : String(e));
    }
  }

  // ---- get_message_html --------------------------------------------------

  async function get_message_html(args: Record<string, unknown>): Promise<ToolResult> {
    try {
      const id = args.id as string;
      const msg = corpus.readMessage(id);
      if (!msg) return err(`Message not found: ${id}`);
      return ok({ path: msg.file });
    } catch (e) {
      return err(e instanceof Error ? e.message : String(e));
    }
  }

  // ---- get_pdf -----------------------------------------------------------

  async function get_pdf(args: Record<string, unknown>): Promise<ToolResult> {
    try {
      const id = args.id as string;
      const msg = corpus.readMessage(id);
      if (!msg) return err(`Message not found: ${id}`);
      const pdfPath = await pdf.messagePdf(msg.stem);
      return ok({ path: pdfPath });
    } catch (e) {
      return err(e instanceof Error ? e.message : String(e));
    }
  }

  // ---- get_record_package ------------------------------------------------

  async function get_record_package(args: Record<string, unknown>): Promise<ToolResult> {
    try {
      const id = args.id as string;
      const msg = corpus.readMessage(id);
      if (!msg) return err(`Message not found: ${id}`);
      const pkgPath = await pdf.recordPackage(msg.stem);
      return ok({ path: pkgPath });
    } catch (e) {
      return err(e instanceof Error ? e.message : String(e));
    }
  }

  // ---- list_attachments --------------------------------------------------

  async function list_attachments(args: Record<string, unknown>): Promise<ToolResult> {
    try {
      const id = args.id as string;
      const msg = corpus.readMessage(id);
      if (!msg) return err(`Message not found: ${id}`);
      const attachments = corpus.attachmentsOf(msg.stem);
      return ok(attachments);
    } catch (e) {
      return err(e instanceof Error ? e.message : String(e));
    }
  }

  // ---- get_attachment ----------------------------------------------------

  async function get_attachment(args: Record<string, unknown>): Promise<ToolResult> {
    try {
      const id = args.id as string;
      const filename = args.filename as string;
      const msg = corpus.readMessage(id);
      if (!msg) return err(`Message not found: ${id}`);
      const attachments = corpus.attachmentsOf(msg.stem);
      const found = attachments.find((a) => a.name === filename);
      if (!found) return err(`Attachment not found: ${filename}`);
      return ok({ path: found.path });
    } catch (e) {
      return err(e instanceof Error ? e.message : String(e));
    }
  }

  // ---- get_thread --------------------------------------------------------

  async function get_thread(args: Record<string, unknown>): Promise<ToolResult> {
    try {
      const id = args.id as string;
      const msg = corpus.readMessage(id);
      if (!msg) return err(`Message not found: ${id}`);

      const superhumanUrl = msg.meta.superhuman ?? "";
      // Shared regex: extract segment after "/thread/" in superhuman://a/thread/CONVID
      const THREAD_ID_RE = /\/thread\/([^/?#]+)/;
      const threadMatch = superhumanUrl.match(THREAD_ID_RE);
      if (!threadMatch) return err(`No thread ID found in superhuman URL: ${superhumanUrl}`);
      const convId = threadMatch[1];

      const entries = await store.ensureIndex();
      const threadEntries = entries
        .filter((e) => {
          if (!e.superhuman) return false;
          const m = e.superhuman.match(THREAD_ID_RE);
          return m ? m[1] === convId : false;
        })
        .sort((a, b) => a.received.localeCompare(b.received))
        .map(({ vector: _v, ...rest }) => rest); // drop vector field

      return ok(threadEntries);
    } catch (e) {
      return err(e instanceof Error ? e.message : String(e));
    }
  }

  // ---- list_recent -------------------------------------------------------

  async function list_recent(args: Record<string, unknown>): Promise<ToolResult> {
    try {
      const since = args.since as string | undefined;
      const from = args.from as string | undefined;
      const limit = (args.limit as number) ?? 20;

      // normalize: "2026-06-22T14:30:00Z" → "2026-06-22 14:30"
      const normalizeSince = (s: string) => s.replace("T", " ").replace(/Z.*$/, "").slice(0, 16);
      const sinceNorm = since ? normalizeSince(since) : undefined;

      let rows = corpus.readIndexTsv();

      if (sinceNorm) {
        rows = rows.filter((r) => r.received >= sinceNorm);
      }
      if (from) {
        const fromLower = from.toLowerCase();
        rows = rows.filter((r) => r.from_name.toLowerCase().includes(fromLower));
      }

      rows.sort((a, b) => b.received.localeCompare(a.received));
      rows = rows.slice(0, limit);

      return ok(rows);
    } catch (e) {
      return err(e instanceof Error ? e.message : String(e));
    }
  }

  // ---- sync_status -------------------------------------------------------

  async function sync_status(_args: Record<string, unknown>): Promise<ToolResult> {
    try {
      return ok({
        lastSync: corpus.lastSync(),
        messageCount: corpus.listMessages().length,
      });
    } catch (e) {
      return err(e instanceof Error ? e.message : String(e));
    }
  }

  // ---- Return map --------------------------------------------------------

  return {
    search_mail,
    grep_mail,
    get_message,
    get_message_html,
    get_pdf,
    get_record_package,
    list_attachments,
    get_attachment,
    get_thread,
    list_recent,
    sync_status,
  };
}

// ---------------------------------------------------------------------------
// registerReadTools
// ---------------------------------------------------------------------------

/**
 * Register all read-only tools on an McpServer instance.
 */
export function registerReadTools(server: McpServer, deps: ReadDeps): void {
  const handlers = buildReadHandlers(deps);

  server.tool(
    "search_mail",
    "Search emails by keyword or semantic query. Returns a ranked list of matching messages.",
    {
      query: z.string().describe("Search query"),
      limit: z.number().int().positive().default(10).describe("Maximum number of results"),
      semantic: z.boolean().default(true).describe("Use semantic (hybrid) search; false = keyword only"),
    },
    { readOnlyHint: true },
    async (args) => handlers.search_mail(args as Record<string, unknown>)
  );

  server.tool(
    "grep_mail",
    "Search emails using a literal substring or regular expression pattern. Returns all matches.",
    {
      pattern: z.string().describe("Search pattern"),
      regex: z.boolean().default(false).describe("Treat pattern as a regular expression"),
      limit: z.number().int().positive().default(20).describe("Maximum number of results"),
    },
    { readOnlyHint: true },
    async (args) => handlers.grep_mail(args as Record<string, unknown>)
  );

  server.tool(
    "get_message",
    "Read a single email message by stem, filename, or EntryID. Returns metadata and plain text.",
    {
      id: z.string().describe("Message stem, .html filename, or EntryID"),
    },
    { readOnlyHint: true },
    async (args) => handlers.get_message(args as Record<string, unknown>)
  );

  server.tool(
    "get_message_html",
    "Get the absolute path to the raw .html file for a message.",
    {
      id: z.string().describe("Message stem, .html filename, or EntryID"),
    },
    { readOnlyHint: true },
    async (args) => handlers.get_message_html(args as Record<string, unknown>)
  );

  server.tool(
    "get_pdf",
    "Render a message to PDF and return the path to the generated file.",
    {
      id: z.string().describe("Message stem, .html filename, or EntryID"),
    },
    { readOnlyHint: true },
    async (args) => handlers.get_pdf(args as Record<string, unknown>)
  );

  server.tool(
    "get_record_package",
    "Render a message and its attachments as a merged PDF record package.",
    {
      id: z.string().describe("Message stem, .html filename, or EntryID"),
    },
    { readOnlyHint: true },
    async (args) => handlers.get_record_package(args as Record<string, unknown>)
  );

  server.tool(
    "list_attachments",
    "List all attachments for a message. Returns an array of {name, path} objects.",
    {
      id: z.string().describe("Message stem, .html filename, or EntryID"),
    },
    { readOnlyHint: true },
    async (args) => handlers.list_attachments(args as Record<string, unknown>)
  );

  server.tool(
    "get_attachment",
    "Get the absolute path to a specific attachment file.",
    {
      id: z.string().describe("Message stem, .html filename, or EntryID"),
      filename: z.string().describe("Attachment filename (exact match)"),
    },
    { readOnlyHint: true },
    async (args) => handlers.get_attachment(args as Record<string, unknown>)
  );

  server.tool(
    "get_thread",
    "Get all messages in the same email thread as a given message, sorted by date ascending.",
    {
      id: z.string().describe("Message stem, .html filename, or EntryID"),
    },
    { readOnlyHint: true },
    async (args) => handlers.get_thread(args as Record<string, unknown>)
  );

  server.tool(
    "list_recent",
    "List recent messages from the index, optionally filtered by date and/or sender.",
    {
      since: z.string().optional().describe("ISO 8601 date string — only return messages received on or after this date"),
      from: z.string().optional().describe("Filter by sender name (case-insensitive substring match)"),
      limit: z.number().int().positive().default(20).describe("Maximum number of results"),
    },
    { readOnlyHint: true },
    async (args) => handlers.list_recent(args as Record<string, unknown>)
  );

  server.tool(
    "sync_status",
    "Return the last sync timestamp and total message count.",
    {},
    { readOnlyHint: true },
    async (args) => handlers.sync_status(args as Record<string, unknown>)
  );
}
