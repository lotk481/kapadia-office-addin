import { MAX_ATTACHMENT_BYTES, SHAREPOINT_FOLDERS, type SharePointFolder } from "./types";

export function suggestFolder(subject: string, body: string, attachmentNames: string[]): SharePointFolder {
  const hay = `${subject} ${body} ${attachmentNames.join(" ")}`.toLowerCase();
  if (/inspect/.test(hay)) return "Inspections";
  if (/title|commitment|survey/.test(hay)) return "Title";
  if (/closing|settlement|deed|hud|closing disclosure/.test(hay)) return "Closing";
  if (/contract|agreement|rider|attorney review|\bar\b/.test(hay)) return "Agreement";
  if (/draft/.test(hay)) return "2. Drafts";
  return "C&R";
}

export function findDuplicateNames(incoming: string[], existing: string[]): string[] {
  const set = new Set(existing.map((n) => n.toLowerCase()));
  return incoming.filter((n) => set.has(n.toLowerCase()));
}

export function oversizedPdfs(files: { name: string; sizeBytes: number }[]): { name: string; sizeBytes: number }[] {
  return files.filter((f) => f.name.toLowerCase().endsWith(".pdf") && f.sizeBytes > MAX_ATTACHMENT_BYTES);
}

export function compressedSize(sizeBytes: number): number {
  return Math.max(Math.round(sizeBytes * 0.28), 1_200_000);
}

export function isSharePointFolder(value: string): value is SharePointFolder {
  return (SHAREPOINT_FOLDERS as readonly string[]).includes(value);
}
