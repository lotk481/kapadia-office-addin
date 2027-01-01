import { extractDocxText } from "./docxText";
import { sanitizeXmlText } from "./highlightDocx";

export const PDF_SKIP_NOTE =
  "[PDF text could not be extracted. The file was skipped, and its bytes were not copied into the document.]";

export const BINARY_SKIP_NOTE =
  "[This file is not readable text. It was skipped, and its bytes were not copied into the document.]";

function latin1(bytes: Uint8Array): string {
  return new TextDecoder("latin1").decode(bytes);
}

export function looksLikePdf(bytes: Uint8Array): boolean {
  return bytes.length >= 4 && bytes[0] === 0x25 && bytes[1] === 0x50 && bytes[2] === 0x44 && bytes[3] === 0x46;
}

export function looksLikeBinary(bytes: Uint8Array): boolean {
  if (looksLikePdf(bytes)) return true;
  const sample = bytes.subarray(0, Math.min(bytes.length, 800));
  let suspicious = 0;
  for (const byte of sample) {
    if (byte === 0 || byte < 9 || (byte > 13 && byte < 32)) suspicious += 1;
  }
  return suspicious > 8;
}

function decodePdfLiteral(literal: string): string {
  return literal
    .replace(/\\n/g, "\n")
    .replace(/\\r/g, "\r")
    .replace(/\\t/g, "\t")
    .replace(/\\\(/g, "(")
    .replace(/\\\)/g, ")")
    .replace(/\\\\/g, "\\")
    .replace(/\\(\d{1,3})/g, (_, oct: string) => String.fromCharCode(parseInt(oct, 8)));
}

function textFromPdfContent(content: string): string[] {
  const found: string[] = [];
  const literal = /\((?:\\.|[^\\)])*\)\s*(?:Tj|'|")/g;
  for (const match of content.matchAll(literal)) {
    const inner = match[0].slice(1, match[0].lastIndexOf(")"));
    const text = decodePdfLiteral(inner).trim();
    if (text) found.push(text);
  }
  const arrays = /\[([\s\S]*?)\]\s*TJ/g;
  for (const match of content.matchAll(arrays)) {
    const parts = [...match[1].matchAll(/\((?:\\.|[^\\)])*\)/g)].map((part) => decodePdfLiteral(part[0].slice(1, -1)));
    const text = parts.join("").trim();
    if (text) found.push(text);
  }
  return found;
}

async function inflatePdfStream(bytes: Uint8Array): Promise<Uint8Array | null> {
  for (const format of ["deflate", "deflate-raw"] as const) {
    try {
      const stream = new Blob([bytes.buffer.slice(bytes.byteOffset, bytes.byteOffset + bytes.byteLength) as ArrayBuffer])
        .stream()
        .pipeThrough(new DecompressionStream(format));
      return new Uint8Array(await new Response(stream).arrayBuffer());
    } catch {
      /* Try the other deflate wrapper. */
    }
  }
  return null;
}

function streamBytes(raw: string, start: number, end: number): Uint8Array {
  let from = start;
  if (raw[from] === "\r") from += 1;
  if (raw[from] === "\n") from += 1;
  let to = end;
  if (raw[to - 1] === "\n") to -= 1;
  if (raw[to - 1] === "\r") to -= 1;
  const slice = raw.slice(from, to);
  const bytes = new Uint8Array(slice.length);
  for (let i = 0; i < slice.length; i += 1) bytes[i] = slice.charCodeAt(i) & 0xff;
  return bytes;
}

export async function extractPdfText(buffer: ArrayBuffer): Promise<string> {
  const bytes = new Uint8Array(buffer);
  const raw = latin1(bytes);
  const pieces = textFromPdfContent(raw);
  const streamRe = /stream\r?\n/g;
  let match: RegExpExecArray | null;
  while ((match = streamRe.exec(raw))) {
    const start = match.index + match[0].length;
    const end = raw.indexOf("endstream", start);
    if (end < 0) break;
    const header = raw.slice(Math.max(0, match.index - 180), match.index);
    const payload = streamBytes(raw, start, end);
    let content = latin1(payload);
    if (/FlateDecode/.test(header)) {
      const inflated = await inflatePdfStream(payload);
      if (!inflated) continue;
      content = latin1(inflated);
    }
    pieces.push(...textFromPdfContent(content));
    streamRe.lastIndex = end + 9;
  }
  const text = sanitizeXmlText(pieces.join("\n").replace(/[^\S\n]+/g, " ").trim());
  return text || PDF_SKIP_NOTE;
}

export async function extractDriveFileText(name: string, buffer: ArrayBuffer): Promise<string> {
  const bytes = new Uint8Array(buffer);
  const lower = name.toLowerCase();
  if (lower.endsWith(".docx")) return sanitizeXmlText(await extractDocxText(buffer));
  if (lower.endsWith(".pdf") || looksLikePdf(bytes)) return sanitizeXmlText(await extractPdfText(buffer));
  if (looksLikeBinary(bytes)) return BINARY_SKIP_NOTE;
  const text = sanitizeXmlText(new TextDecoder("utf-8", { fatal: false }).decode(bytes)).trim();
  if (!text || looksLikeBinary(new TextEncoder().encode(text.slice(0, 800)))) return BINARY_SKIP_NOTE;
  return sanitizeXmlText(text.slice(0, 20000));
}
