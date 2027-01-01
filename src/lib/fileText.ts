import { extractDocxText } from "./docxText";
import { sanitizeXmlText } from "./highlightDocx";
import { isReadableText } from "./textQuality";

export const PDF_SKIP_NOTE =
  "[PDF text could not be extracted. The file was skipped, and its bytes were not copied into the document.]";

export const BINARY_SKIP_NOTE =
  "[This file is not readable text. It was skipped, and its bytes were not copied into the document.]";

const TEXT_EXTENSIONS = [".txt", ".md", ".csv", ".html", ".htm"];

export function looksLikePdf(bytes: Uint8Array): boolean {
  return bytes.length >= 4 && bytes[0] === 0x25 && bytes[1] === 0x50 && bytes[2] === 0x44 && bytes[3] === 0x46;
}

async function loadPdfJs() {
  if (typeof window === "undefined") {
    const pdfjs = await import("pdfjs-dist/legacy/build/pdf.mjs");
    const { pathToFileURL } = await import("node:url");
    const { createRequire } = await import("node:module");
    const require = createRequire(import.meta.url);
    pdfjs.GlobalWorkerOptions.workerSrc = pathToFileURL(require.resolve("pdfjs-dist/legacy/build/pdf.worker.mjs")).href;
    return pdfjs;
  }
  const pdfjs = await import("pdfjs-dist");
  const base = process.env.NEXT_PUBLIC_BASE_PATH ?? "/kapadia-office-addin";
  pdfjs.GlobalWorkerOptions.workerSrc = `${base}/pdf.worker.min.mjs`;
  return pdfjs;
}

export async function extractPdfText(buffer: ArrayBuffer): Promise<string> {
  try {
    const pdfjs = await loadPdfJs();
    const doc = await pdfjs.getDocument({
      data: new Uint8Array(buffer),
      disableFontFace: true,
      isEvalSupported: false,
      useSystemFonts: true,
    }).promise;
    const pages: string[] = [];
    const limit = Math.min(doc.numPages, 30);
    for (let pageNumber = 1; pageNumber <= limit; pageNumber += 1) {
      const page = await doc.getPage(pageNumber);
      const content = await page.getTextContent();
      const line = content.items
        .map((item) => ("str" in item ? item.str : ""))
        .join(" ")
        .replace(/\s+/g, " ")
        .trim();
      if (line) pages.push(line);
    }
    const text = sanitizeXmlText(pages.join("\n")).trim();
    const letters = (text.match(/[A-Za-z]/g) ?? []).length;
    if (letters < 20 || !isReadableText(text)) return PDF_SKIP_NOTE;
    return text.slice(0, 20000);
  } catch {
    return PDF_SKIP_NOTE;
  }
}

function utf8Text(bytes: Uint8Array): string | null {
  try {
    const text = sanitizeXmlText(new TextDecoder("utf-8", { fatal: true }).decode(bytes)).trim();
    return text && isReadableText(text) ? text.slice(0, 20000) : null;
  } catch {
    return null;
  }
}

export async function extractDriveFileText(name: string, buffer: ArrayBuffer): Promise<string> {
  const bytes = new Uint8Array(buffer);
  const lower = name.toLowerCase();
  if (lower.endsWith(".docx")) {
    const text = sanitizeXmlText(await extractDocxText(buffer));
    return isReadableText(text) ? text : BINARY_SKIP_NOTE;
  }
  if (lower.endsWith(".pdf") || looksLikePdf(bytes)) return extractPdfText(buffer);
  if (TEXT_EXTENSIONS.some((ext) => lower.endsWith(ext))) {
    return utf8Text(bytes) ?? BINARY_SKIP_NOTE;
  }
  return BINARY_SKIP_NOTE;
}
