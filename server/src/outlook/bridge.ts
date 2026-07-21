/**
 * outlook/bridge.ts — Node → VBScript bridge for Outlook COM actions
 *
 * All VBScript invocations use execFile with an argv array (never string
 * concatenation) to prevent argument injection.
 *
 * Exported functions:
 *   validateEntryId(id)  — boolean; also used as a guard inside action fns
 *   syncNow()            — run SyncAllMail.vbs (full mailbox sync)
 *   archive(entryId)     — move message to Archive via mail-actions.vbs
 *   display(entryId)     — open message in Outlook via mail-actions.vbs
 */

import { execFile as _execFile } from "node:child_process";
import { promisify } from "node:util";
import { vbsPath } from "../paths.ts";

const execFile = promisify(_execFile);

// ---------------------------------------------------------------------------
// Entry-ID validation
// ---------------------------------------------------------------------------

/**
 * Outlook EntryIDs are uppercase hex strings.
 * We accept A-Za-z0-9 (tolerate lower-case hex) and require 20–512 chars.
 * Anything else — spaces, punctuation, path chars — is rejected.
 */
export function validateEntryId(id: string): boolean {
  if (typeof id !== "string") return false;
  if (id.length < 20 || id.length > 512) return false;
  return /^[A-Za-z0-9]+$/.test(id);
}

/** Throw if id is not a valid EntryID. */
function assertValidId(id: string): void {
  if (!validateEntryId(id)) {
    throw new Error(`Invalid EntryID: "${id}"`);
  }
}

// ---------------------------------------------------------------------------
// syncNow
// ---------------------------------------------------------------------------

export interface SyncResult {
  stdout: string;
  code: number;
}

/**
 * Run SyncAllMail.vbs via cscript //nologo.
 * Resolves with { stdout, code: 0 } on success.
 * Rejects on non-zero exit.
 */
export async function syncNow(): Promise<SyncResult> {
  const script = vbsPath("SyncAllMail");
  try {
    const { stdout } = await execFile("cscript", ["//nologo", script]);
    return { stdout: stdout ?? "", code: 0 };
  } catch (err: unknown) {
    // execFile rejects on non-zero exit; surface stdout + code if available
    const e = err as { stdout?: string; code?: number; message?: string };
    return {
      stdout: e.stdout ?? e.message ?? String(err),
      code: e.code ?? 1,
    };
  }
}

// ---------------------------------------------------------------------------
// archive
// ---------------------------------------------------------------------------

export interface ArchiveResult {
  ok: boolean;
  message: string;
}

/**
 * Move a message to Archive.
 * Throws synchronously (before spawning) if entryId fails validation.
 */
export async function archive(entryId: string): Promise<ArchiveResult> {
  assertValidId(entryId); // throws if invalid — no process spawned

  const script = vbsPath("mail-actions");
  try {
    const { stdout } = await execFile("cscript", [
      "//nologo",
      script,
      "archive",
      entryId,
    ]);
    const out = (stdout ?? "").trim();
    const ok = out.startsWith("OK");
    return { ok, message: out };
  } catch (err: unknown) {
    const e = err as { stdout?: string; message?: string };
    const out = (e.stdout ?? e.message ?? String(err)).trim();
    const ok = out.startsWith("OK");
    return { ok, message: out };
  }
}

// ---------------------------------------------------------------------------
// display
// ---------------------------------------------------------------------------

export interface DisplayResult {
  ok: boolean;
}

/**
 * Open a message in the Outlook reading pane.
 * Throws synchronously (before spawning) if entryId fails validation.
 */
export async function display(entryId: string): Promise<DisplayResult> {
  assertValidId(entryId); // throws if invalid — no process spawned

  const script = vbsPath("mail-actions");
  try {
    const { stdout } = await execFile("cscript", [
      "//nologo",
      script,
      "display",
      entryId,
    ]);
    const ok = (stdout ?? "").trim().startsWith("OK");
    return { ok };
  } catch (err: unknown) {
    const e = err as { stdout?: string };
    const ok = (e.stdout ?? "").trim().startsWith("OK");
    return { ok };
  }
}
