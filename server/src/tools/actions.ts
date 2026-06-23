/**
 * tools/actions.ts — action (write) MCP tools for the Camron Mail server
 *
 * Exports:
 *   Bridge                       — dependency interface for the Outlook bridge
 *   buildActionHandlers(deps)    — returns {[toolName]: handler} map (used in tests)
 *   registerActionTools(server, deps) — registers all action tools on a McpServer instance
 */

import { z } from "zod";
import { execFile as _execFile } from "node:child_process";
import { promisify } from "node:util";
import type { McpServer } from "@modelcontextprotocol/sdk/server/mcp.js";
import { invalidateCache as storeInvalidateCache } from "../index/store.ts";

const execFile = promisify(_execFile);

// ---------------------------------------------------------------------------
// Bridge interface (injectable for testing)
// ---------------------------------------------------------------------------

export interface Bridge {
  syncNow(): Promise<{ stdout: string; code: number }>;
  archive(entryId: string): Promise<{ ok: boolean; message: string }>;
  display(entryId: string): Promise<{ ok: boolean }>;
}

// ---------------------------------------------------------------------------
// Deps type
// ---------------------------------------------------------------------------

export interface ActionDeps {
  bridge: Bridge;
  corpus: {
    readMessage(idOrStem: string): { meta: Record<string, string>; text: string; file: string; stem: string; html: string } | null;
    entryIdOf(idOrStem: string): string | null;
    invalidateCache(): void;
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
// buildActionHandlers
// ---------------------------------------------------------------------------

/**
 * Build a map of { toolName: handler } for all action tools.
 * Used directly in tests and consumed by registerActionTools.
 */
export function buildActionHandlers(
  deps: ActionDeps
): Record<string, (args: Record<string, unknown>) => Promise<ToolResult>> {
  const { bridge, corpus } = deps;

  // ---- sync_now ------------------------------------------------------------

  async function sync_now(_args: Record<string, unknown>): Promise<ToolResult> {
    try {
      const result = await bridge.syncNow();
      if (result.code !== 0) {
        return err(`sync failed with exit code ${result.code}: ${result.stdout.slice(-500)}`);
      }
      corpus.invalidateCache();
      storeInvalidateCache();
      return ok({ stdout: result.stdout.slice(-500), code: result.code });
    } catch (e) {
      return err(e instanceof Error ? e.message : String(e));
    }
  }

  // ---- open_in_superhuman --------------------------------------------------

  async function open_in_superhuman(args: Record<string, unknown>): Promise<ToolResult> {
    try {
      const id = args.id as string;
      const msg = corpus.readMessage(id);
      if (!msg) return err(`Message not found: ${id}`);

      const link = msg.meta.superhuman;
      if (!link || !/^superhuman:\/\/[A-Za-z0-9@._\/=+-]+$/.test(link)) {
        return err(`No valid superhuman link for message: ${id}`);
      }

      await execFile("rundll32.exe", ["url.dll,FileProtocolHandler", link]);
      return ok({ ok: true, link });
    } catch (e) {
      return err(e instanceof Error ? e.message : String(e));
    }
  }

  // ---- open_in_outlook -----------------------------------------------------

  async function open_in_outlook(args: Record<string, unknown>): Promise<ToolResult> {
    try {
      const id = args.id as string;
      const msg = corpus.readMessage(id);
      if (!msg) return err(`Message not found: ${id}`);

      const entryId = corpus.entryIdOf(id);
      if (!entryId) return err(`EntryID not found for message: ${id}`);

      const result = await bridge.display(entryId);
      if (!result.ok) {
        return err(`open_in_outlook failed for message: ${id}`);
      }
      return ok(result);
    } catch (e) {
      return err(e instanceof Error ? e.message : String(e));
    }
  }

  // ---- complete_message ----------------------------------------------------

  async function complete_message(args: Record<string, unknown>): Promise<ToolResult> {
    try {
      const id = args.id as string;
      const entryId = corpus.entryIdOf(id);
      if (!entryId) return err(`Message not found: ${id}`);

      const result = await bridge.archive(entryId);
      if (!result.ok) {
        return err(`archive failed for message: ${id} — ${result.message}`);
      }
      return ok(result);
    } catch (e) {
      return err(e instanceof Error ? e.message : String(e));
    }
  }

  // ---- Return map ----------------------------------------------------------

  return {
    sync_now,
    open_in_superhuman,
    open_in_outlook,
    complete_message,
  };
}

// ---------------------------------------------------------------------------
// registerActionTools
// ---------------------------------------------------------------------------

/**
 * Register all action tools on an McpServer instance.
 */
export function registerActionTools(server: McpServer, deps: ActionDeps): void {
  const handlers = buildActionHandlers(deps);

  server.tool(
    "sync_now",
    "Trigger an Outlook mailbox sync. Returns stdout output and exit code.",
    {},
    { readOnlyHint: false },
    async (_args) => handlers.sync_now(_args as Record<string, unknown>)
  );

  server.tool(
    "open_in_superhuman",
    "Open a message in Superhuman using its superhuman:// deep link.",
    { id: z.string().describe("Message stem, .html filename, or EntryID") },
    { readOnlyHint: false },
    async (args) => handlers.open_in_superhuman(args as Record<string, unknown>)
  );

  server.tool(
    "open_in_outlook",
    "Open a message in the Outlook reading pane.",
    { id: z.string().describe("Message stem, .html filename, or EntryID") },
    { readOnlyHint: false },
    async (args) => handlers.open_in_outlook(args as Record<string, unknown>)
  );

  server.tool(
    "complete_message",
    "Archive (complete) a message by moving it to the Archive folder in Outlook.",
    { id: z.string().describe("Message stem, .html filename, or EntryID") },
    { readOnlyHint: false, destructiveHint: true },
    async (args) => handlers.complete_message(args as Record<string, unknown>)
  );
}
