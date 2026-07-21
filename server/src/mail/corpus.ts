/**
 * mail/corpus.ts — corpus access layer
 *
 * All reads are confined to `mailDir` (from paths.ts or the MAIL_DIR env var).
 * Path traversal via ".." or absolute paths in caller-supplied ids is rejected.
 *
 * Lazy in-memory maps are built on first use and shared across calls within
 * the same process lifetime.  Call `invalidateCache()` to force a rebuild
 * (e.g. after a sync).
 */

import fs from "node:fs";
import path from "node:path";
import { mailDir } from "../paths.ts";
import { parseWMeta, extractText, messageStem } from "./parse.ts";

// ---------------------------------------------------------------------------
// Types
// ---------------------------------------------------------------------------

export interface MessageEntry {
  /** Absolute path to the .html file */
  file: string;
  /** YYYY-MM-DD_HHMM_<id12>  (no subject segment, no extension) */
  stem: string;
}

export interface Message extends MessageEntry {
  meta: Record<string, string>;
  html: string;
  text: string;
}

export interface AttachmentEntry {
  name: string;
  path: string;
}

export interface IndexRow {
  filename: string;
  received: string;
  from_name: string;
  subject: string;
  folder: string;
  categories: string;
  has_attachments: string;
  superhuman: string;
}

// ---------------------------------------------------------------------------
// Path safety
// ---------------------------------------------------------------------------

/**
 * Reject any caller-supplied path segment that would escape mailDir.
 * Throws if the resolved path would be outside mailDir.
 */
function assertInsideMailDir(resolvedPath: string): void {
  const rel = path.relative(mailDir, resolvedPath);
  if (rel.startsWith("..") || path.isAbsolute(rel)) {
    throw new Error(`Path escape rejected: ${resolvedPath}`);
  }
}

// ---------------------------------------------------------------------------
// Lazy index
// ---------------------------------------------------------------------------

interface Index {
  /** stem → absolute file path */
  stemToFile: Map<string, string>;
  /** entryid (lower-case) → absolute file path */
  entryIdToFile: Map<string, string>;
  /** All entries, in readdir order */
  entries: MessageEntry[];
}

let _index: Index | null = null;

function buildIndex(): Index {
  const stemToFile = new Map<string, string>();
  const entryIdToFile = new Map<string, string>();
  const entries: MessageEntry[] = [];

  let names: string[];
  try {
    names = fs.readdirSync(mailDir);
  } catch {
    // mailDir doesn't exist — return empty index
    return { stemToFile, entryIdToFile, entries };
  }

  for (const name of names) {
    // Skip non-html, _-prefixed files, and the _legacy-import directory
    if (!name.endsWith(".html")) continue;
    if (name.startsWith("_")) continue;

    const file = path.join(mailDir, name);
    const stem = messageStem(name);

    stemToFile.set(stem, file);
    entries.push({ file, stem });

    // Eagerly read WMETA for entryid indexing would be slow for 3000+ files.
    // We do it lazily in getOrBuildEntryIdMap().
  }

  return { stemToFile, entryIdToFile, entries };
}

/**
 * Populate the entryid map lazily — only called when we need to resolve by id.
 * We read each file just once; subsequent calls reuse the cached map.
 */
function ensureEntryIdMap(index: Index): void {
  if (index.entryIdToFile.size > 0) return; // already populated
  for (const entry of index.entries) {
    try {
      const html = fs.readFileSync(entry.file, "utf8");
      const meta = parseWMeta(html);
      if (meta.entryid) {
        index.entryIdToFile.set(meta.entryid.toLowerCase(), entry.file);
      }
    } catch {
      // skip unreadable files
    }
  }
}

function getIndex(): Index {
  if (!_index) _index = buildIndex();
  return _index;
}

/** Force a full rebuild on next access (e.g. after sync_now). */
export function invalidateCache(): void {
  _index = null;
}

// ---------------------------------------------------------------------------
// listMessages
// ---------------------------------------------------------------------------

/**
 * Return all message entries (*.html, excluding _-prefixed and _legacy-import).
 */
export function listMessages(): MessageEntry[] {
  return getIndex().entries;
}

// ---------------------------------------------------------------------------
// readMessage
// ---------------------------------------------------------------------------

/**
 * Read a message by stem, by .html filename (basename only), or by EntryID.
 * Returns null if not found.
 */
export function readMessage(idOrStem: string): Message | null {
  // Reject path traversal attempts
  if (idOrStem.includes("..") || path.isAbsolute(idOrStem)) {
    return null;
  }

  const index = getIndex();
  let file: string | undefined;

  // 1. Try stem (exact match)
  file = index.stemToFile.get(idOrStem);

  // 2. Try as a .html filename (basename)
  if (!file) {
    const base = path.basename(idOrStem);
    if (base.endsWith(".html")) {
      const candidate = path.join(mailDir, base);
      if (index.stemToFile.has(messageStem(base))) {
        file = candidate;
      }
    }
  }

  // 3. Try as an entryid (hex)
  if (!file) {
    ensureEntryIdMap(index);
    file = index.entryIdToFile.get(idOrStem.toLowerCase());
  }

  if (!file) return null;

  // Safety: confirm file is inside mailDir
  try {
    assertInsideMailDir(file);
  } catch {
    return null;
  }

  let html: string;
  try {
    html = fs.readFileSync(file, "utf8");
  } catch {
    return null;
  }

  const meta = parseWMeta(html);
  const text = extractText(html);
  const stem = messageStem(path.basename(file));

  return { file, stem, meta, html, text };
}

// ---------------------------------------------------------------------------
// entryIdOf
// ---------------------------------------------------------------------------

/**
 * Resolve the EntryID for a given stem, filename, or EntryID.
 * Returns null if not found.
 */
export function entryIdOf(idOrStem: string): string | null {
  const msg = readMessage(idOrStem);
  if (!msg) return null;
  return msg.meta.entryid || null;
}

// ---------------------------------------------------------------------------
// attachmentsOf
// ---------------------------------------------------------------------------

/**
 * Return the list of attachment files for a given stem.
 * Looks under <mailDir>/_attachments/<stem>/.
 * Returns [] if the directory doesn't exist.
 */
export function attachmentsOf(stem: string): AttachmentEntry[] {
  // Reject traversal
  if (stem.includes("..") || path.isAbsolute(stem)) return [];

  const dir = path.join(mailDir, "_attachments", stem);

  try {
    assertInsideMailDir(dir);
  } catch {
    return [];
  }

  let names: string[];
  try {
    names = fs.readdirSync(dir);
  } catch {
    return [];
  }

  return names.map((name) => ({
    name,
    path: path.join(dir, name),
  }));
}

// ---------------------------------------------------------------------------
// readIndexTsv
// ---------------------------------------------------------------------------

/**
 * Parse _index.tsv into an array of row objects.
 * Columns (tab-separated, first row is header):
 *   filename, received, from_name, subject, folder, categories, has_attachments, superhuman
 */
export function readIndexTsv(): IndexRow[] {
  const tsv = path.join(mailDir, "_index.tsv");
  try {
    assertInsideMailDir(tsv);
  } catch {
    return [];
  }

  let content: string;
  try {
    content = fs.readFileSync(tsv, "utf8");
  } catch {
    return [];
  }

  const lines = content.split(/\r?\n/);
  if (lines.length < 2) return [];

  const headers = lines[0].split("\t");

  const rows: IndexRow[] = [];
  for (let i = 1; i < lines.length; i++) {
    const line = lines[i];
    if (!line.trim()) continue;
    const cols = line.split("\t");
    const row: Partial<IndexRow> = {};
    for (let j = 0; j < headers.length; j++) {
      (row as Record<string, string>)[headers[j]] = cols[j] ?? "";
    }
    rows.push(row as IndexRow);
  }

  return rows;
}

// ---------------------------------------------------------------------------
// lastSync
// ---------------------------------------------------------------------------

/**
 * Return the contents of _last-sync.txt (trimmed).
 * Returns "" if the file doesn't exist.
 */
export function lastSync(): string {
  const file = path.join(mailDir, "_last-sync.txt");
  try {
    assertInsideMailDir(file);
    return fs.readFileSync(file, "utf8").trim();
  } catch {
    return "";
  }
}
