/**
 * pdf/render.ts — HTML → PDF rendering + record-package assembly
 *
 * messagePdf(stem)      — render the message .html to a temp PDF using
 *                         headless Edge (primary) or Chrome (fallback).
 *                         Returns the absolute path to the PDF file.
 *
 * recordPackage(stem)   — messagePdf + append every attachment that is:
 *                           - a PDF  → copy pages via pdf-lib
 *                           - PNG/JPG → embed as a full A4 page via pdf-lib
 *                         Returns the absolute path to the merged PDF file.
 *
 * Both functions throw if no browser is found or if the .html file for the
 * stem does not exist.
 */

import { execFile as _execFile } from "node:child_process";
import { promisify } from "node:util";
import fs from "node:fs";
import path from "node:path";
import os from "node:os";
import { pathToFileURL } from "node:url";
import { PDFDocument } from "pdf-lib";
import { listMessages } from "../mail/corpus.ts";
import { attachmentsOf } from "../mail/corpus.ts";
import { messageStem } from "../mail/parse.ts";
import { mailDir } from "../paths.ts";

const execFile = promisify(_execFile);

// ---------------------------------------------------------------------------
// Browser detection
// ---------------------------------------------------------------------------

const BROWSER_CANDIDATES = [
  "C:\\Program Files (x86)\\Microsoft\\Edge\\Application\\msedge.exe",
  "C:\\Program Files\\Google\\Chrome\\Application\\chrome.exe",
];

function findBrowser(): string | null {
  for (const candidate of BROWSER_CANDIDATES) {
    if (fs.existsSync(candidate)) return candidate;
  }
  return null;
}

// ---------------------------------------------------------------------------
// Helpers
// ---------------------------------------------------------------------------

function htmlPathForStem(stem: string): string | null {
  // stem = YYYY-MM-DD_HHMM_<id12>
  // The .html filename includes a subject slug between HHMM and id12.
  // We must scan the corpus to find the matching file.
  const all = listMessages();
  const entry = all.find((e) => e.stem === stem);
  if (!entry) return null;
  return entry.file;
}

function tempPdfPath(label: string): string {
  // temp PDFs are not auto-deleted (POC)
  const dir = fs.mkdtempSync(path.join(os.tmpdir(), "camron-mail-"));
  return path.join(dir, `${label}-${Date.now()}.pdf`);
}

// ---------------------------------------------------------------------------
// messagePdf
// ---------------------------------------------------------------------------

/**
 * Render the message .html for `stem` to a temporary PDF file.
 * Uses headless Edge (primary) or Chrome (fallback).
 * Returns the absolute path to the PDF.
 * Throws if no browser found or if the .html cannot be located.
 */
export async function messagePdf(stem: string): Promise<string> {
  const browser = findBrowser();
  if (!browser) {
    throw new Error(
      "No browser found for PDF rendering. Install Edge or Chrome."
    );
  }

  const htmlPath = htmlPathForStem(stem);
  if (!htmlPath) {
    throw new Error(`No .html file found for stem: ${stem}`);
  }

  const outPath = tempPdfPath(stem.slice(-12)); // use id12 for uniqueness

  const fileUrl = pathToFileURL(htmlPath).href;

  await execFile(browser, [
    "--headless",
    "--disable-gpu",
    "--no-pdf-header-footer",
    `--print-to-pdf=${outPath}`,
    fileUrl,
  ]);

  if (!fs.existsSync(outPath)) {
    throw new Error(`Browser ran but output PDF not found at: ${outPath}`);
  }

  return outPath;
}

// ---------------------------------------------------------------------------
// recordPackage
// ---------------------------------------------------------------------------

/**
 * Build a "record package" PDF: the message PDF followed by all PDF and
 * image attachments, merged into a single document.
 * Returns the absolute path to the merged PDF file.
 */
export async function recordPackage(stem: string): Promise<string> {
  const msgPdfPath = await messagePdf(stem);
  const attachments = attachmentsOf(stem);

  // Build list of attachments to merge (PDFs and images)
  const pdfAttachments = attachments.filter((a) =>
    a.name.toLowerCase().endsWith(".pdf")
  );
  const imgAttachments = attachments.filter((a) => {
    const ext = a.name.toLowerCase();
    return ext.endsWith(".png") || ext.endsWith(".jpg") || ext.endsWith(".jpeg");
  });

  // If no attachments to append, just return the message PDF
  if (pdfAttachments.length === 0 && imgAttachments.length === 0) {
    return msgPdfPath;
  }

  // Merge
  const merged = await PDFDocument.create();

  // 1. Copy pages from the message PDF
  {
    const msgBytes = fs.readFileSync(msgPdfPath);
    const msgDoc = await PDFDocument.load(msgBytes);
    const pages = await merged.copyPages(msgDoc, msgDoc.getPageIndices());
    for (const page of pages) merged.addPage(page);
  }

  // 2. Append PDF attachments
  for (const att of pdfAttachments) {
    try {
      const attBytes = fs.readFileSync(att.path);
      const attDoc = await PDFDocument.load(attBytes);
      const pages = await merged.copyPages(attDoc, attDoc.getPageIndices());
      for (const page of pages) merged.addPage(page);
    } catch {
      // Skip unreadable or corrupt PDFs
    }
  }

  // 3. Embed image attachments as full A4 pages
  const A4_W = 595.28; // points
  const A4_H = 841.89;

  for (const att of imgAttachments) {
    try {
      const imgBytes = fs.readFileSync(att.path);
      const ext = att.name.toLowerCase();

      let pdfImg;
      if (ext.endsWith(".png")) {
        pdfImg = await merged.embedPng(imgBytes);
      } else {
        pdfImg = await merged.embedJpg(imgBytes);
      }

      const page = merged.addPage([A4_W, A4_H]);

      // Scale to fit the page with a small margin
      const margin = 30;
      const maxW = A4_W - margin * 2;
      const maxH = A4_H - margin * 2;
      const scale = Math.min(maxW / pdfImg.width, maxH / pdfImg.height, 1);
      const drawW = pdfImg.width * scale;
      const drawH = pdfImg.height * scale;

      page.drawImage(pdfImg, {
        x: (A4_W - drawW) / 2,
        y: (A4_H - drawH) / 2,
        width: drawW,
        height: drawH,
      });
    } catch {
      // Skip unreadable images
    }
  }

  const mergedBytes = await merged.save();
  const outPath = tempPdfPath(`${stem.slice(-12)}-pkg`);
  fs.writeFileSync(outPath, mergedBytes);

  return outPath;
}
