const SENSITIVE = [
  /\b(aba|routing)\s*(no\.?|number|#)?\s*[:#]?\s*\d{9}\b/i,
  /\b(account|acct)\s*(no\.?|number|#)\s*[:#]?\s*[\dx*-]{6,}/i,
  /\bswift\s*(code)?\s*[:#]?\s*[a-z]{6}[a-z0-9]{2,5}\b/i,
  /\biban\s*[:#]?\s*[a-z]{2}\d{2}[a-z0-9 ]{10,}/i,
  /\b\d{3}-\d{2}-\d{4}\b/,
  /social security (no|number)/i,
];

export function containsSensitive(text: string): boolean {
  const t = String(text || "");
  return SENSITIVE.some((re) => re.test(t));
}

export function isSensitiveAttachmentName(name: string): boolean {
  return /\bwire|bank (letter|info|instructions)|routing|\bssn\b|w-?9\b/i.test(String(name || ""));
}

export function isBlockedFolderName(name: string): boolean {
  return /\bwire|\bbank(ing)?\b|\bach\b|\bssn\b|social security/i.test(String(name || ""));
}
