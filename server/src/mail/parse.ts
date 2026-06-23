/**
 * mail/parse.ts — message parsing utilities
 *
 * - parseWMeta(html)   → Record<string,string> with the 8 WMETA keys
 * - extractText(html)  → clean body text (WMETA stripped, header div stripped,
 *                        style/script stripped, tags stripped, data: URIs dropped,
 *                        entities decoded, whitespace collapsed)
 * - messageStem(filename) → YYYY-MM-DD_HHMM_<id12> (drops subject segment)
 */

// ---------------------------------------------------------------------------
// WMETA keys present in every message
// ---------------------------------------------------------------------------
const WMETA_KEYS = [
  "received",
  "from_name",
  "subject",
  "folder",
  "categories",
  "has_attachments",
  "entryid",
  "superhuman",
] as const;

export type WMeta = Record<(typeof WMETA_KEYS)[number], string>;

/**
 * Parse the <!--WMETA … --> comment at the top of a message HTML file.
 * Returns an object with all 8 keys; missing keys default to "".
 */
export function parseWMeta(html: string): Record<string, string> {
  const result: Record<string, string> = Object.fromEntries(
    WMETA_KEYS.map((k) => [k, ""])
  );

  const match = html.match(/<!--WMETA([\s\S]*?)-->/);
  if (!match) return result;

  const block = match[1];
  for (const line of block.split("\n")) {
    const colon = line.indexOf(":");
    if (colon === -1) continue;
    const key = line.slice(0, colon).trim().toLowerCase();
    const value = line.slice(colon + 1).trim();
    if (key in result) {
      result[key] = value;
    }
  }

  return result;
}

// ---------------------------------------------------------------------------
// extractText
// ---------------------------------------------------------------------------

function decodeEntities(s: string): string {
  return s
    .replace(/&amp;/g, "&")
    .replace(/&lt;/g, "<")
    .replace(/&gt;/g, ">")
    .replace(/&quot;/g, '"')
    .replace(/&#39;/g, "'")
    .replace(/&nbsp;/g, " ");
}

/**
 * Strip the wmsg-header div (first opening <div class="wmsg-header"…> through
 * its matching </div>). We use a simple bracket-counter so nested divs are
 * handled correctly.
 */
function stripWmsgHeader(html: string): string {
  const startRe = /<div[^>]*class="wmsg-header"[^>]*>/i;
  const m = startRe.exec(html);
  if (!m) return html;

  let depth = 1;
  let pos = m.index + m[0].length;

  while (pos < html.length && depth > 0) {
    const openIdx = html.indexOf("<div", pos);
    const closeIdx = html.indexOf("</div", pos);

    if (closeIdx === -1) break; // malformed

    if (openIdx !== -1 && openIdx < closeIdx) {
      depth++;
      pos = openIdx + 4;
    } else {
      depth--;
      pos = closeIdx + 6; // skip past "</div>"
      // advance past the closing ">"
      const gt = html.indexOf(">", pos - 1);
      if (gt !== -1) pos = gt + 1;
    }
  }

  return html.slice(0, m.index) + " " + html.slice(pos);
}

/**
 * Extract clean body text from a message HTML file.
 *
 * Steps:
 * 1. Remove <!--WMETA … -->
 * 2. Remove <div class="wmsg-header" … > … </div>
 * 3. Remove <style … </style> and <script … </script> blocks
 * 4. Replace HTML tags with space
 * 5. Remove data: URIs (inline blobs)
 * 6. Decode basic HTML entities
 * 7. Collapse whitespace
 */
export function extractText(html: string): string {
  // 1. Strip WMETA comment
  let s = html.replace(/<!--WMETA[\s\S]*?-->/g, " ");

  // 2. Strip wmsg-header div
  s = stripWmsgHeader(s);

  // 3. Strip <style> and <script> blocks (greedy-safe with [\s\S]*?)
  s = s.replace(/<style[\s\S]*?<\/style>/gi, " ");
  s = s.replace(/<script[\s\S]*?<\/script>/gi, " ");

  // 4. Replace all remaining HTML tags with a space
  s = s.replace(/<[^>]+>/g, " ");

  // 5. Drop data: URIs (they appear as attribute values after tag removal
  //    has failed to catch inline event handlers, or in leftover attr text)
  s = s.replace(/data:[^\s"')\]]+/gi, " ");

  // 6. Decode entities
  s = decodeEntities(s);

  // 7. Collapse whitespace (including \r, \n, \t)
  s = s.replace(/\s+/g, " ").trim();

  return s;
}

// ---------------------------------------------------------------------------
// messageStem
// ---------------------------------------------------------------------------

/**
 * Derive the message stem from a filename.
 *
 * Filename format: YYYY-MM-DD_HHMM_<subject-words>_<id12>.html
 * Stem format:     YYYY-MM-DD_HHMM_<id12>
 *
 * "First 15 chars" = "YYYY-MM-DD_HHMM" (15 characters).
 * "Last 12 chars before ext" = the trailing 12-char hex id before ".html".
 *
 * Works with or without the ".html" extension in the input.
 */
export function messageStem(filename: string): string {
  // Strip directory component if present
  const base = filename.replace(/^.*[\\/]/, "");

  // Remove .html extension
  const noExt = base.endsWith(".html") ? base.slice(0, -5) : base;

  // First 15 chars: "YYYY-MM-DD_HHMM"
  const prefix = noExt.slice(0, 15);

  // Last 12 chars: the id segment
  const id12 = noExt.slice(-12);

  return `${prefix}_${id12}`;
}
