const SKIP_PREFIXES = ["[PDF text could not", "[This file is not readable", "[Skipped "];

export function isSkipNote(text: string): boolean {
  return SKIP_PREFIXES.some((prefix) => text.trim().startsWith(prefix));
}

/** Drop binary or Latin-1 garbage. Clean legal text is mostly letters, spaces, and short tokens. */
export function isReadableText(text: string): boolean {
  const sample = text.slice(0, 4000);
  if (!sample.trim() || isSkipNote(sample)) return false;
  let printable = 0;
  let letters = 0;
  for (const char of sample) {
    const code = char.charCodeAt(0);
    if (code === 9 || code === 10 || code === 13 || (code >= 32 && code !== 127)) printable += 1;
    if (/[A-Za-z]/.test(char)) letters += 1;
  }
  if (printable / sample.length < 0.85) return false;
  if (sample.length > 40 && letters / sample.length < 0.45) return false;
  const longest = sample.split(/\s+/).reduce((max, token) => Math.max(max, token.length), 0);
  if (longest > 60) return false;
  return true;
}

export function readableBlank(token: string): boolean {
  if (/^_{3,}$/.test(token) || /^TBD$/i.test(token)) return true;
  const inner = token.startsWith("[") && token.endsWith("]") ? token.slice(1, -1) : token;
  if (!inner || inner.length > 80) return false;
  const letters = (inner.match(/[A-Za-z]/g) ?? []).length;
  const words = inner.match(/[A-Za-z]{2,}/g) ?? [];
  return letters >= 3 && words.length >= 1 && letters / inner.length >= 0.55;
}

export function fileStem(name: string): string {
  return name.replace(/^.*:\s*/, "").replace(/\.[^.]+$/, "").trim().toLowerCase();
}

/** When a docx and a PDF share a base name, keep the docx and skip the PDF. */
export function dropPdfTwins<T extends { name: string }>(files: T[]): { kept: T[]; skipped: string[] } {
  const docxStems = new Set(
    files.filter((file) => file.name.toLowerCase().endsWith(".docx")).map((file) => fileStem(file.name)),
  );
  const kept: T[] = [];
  const skipped: string[] = [];
  for (const file of files) {
    if (file.name.toLowerCase().endsWith(".pdf") && docxStems.has(fileStem(file.name))) {
      skipped.push(file.name);
      continue;
    }
    kept.push(file);
  }
  return { kept, skipped };
}
