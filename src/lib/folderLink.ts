export type FolderTarget = {
  url: string;
  name: string;
  folderUrl: string;
};

export function encodeShareId(url: string): string {
  const bytes = new TextEncoder().encode(url);
  let binary = "";
  bytes.forEach((byte) => {
    binary += String.fromCharCode(byte);
  });
  return `u!${btoa(binary).replace(/\+/g, "-").replace(/\//g, "_").replace(/=+$/g, "")}`;
}

export function parentFolderUrl(fileUrl: string): string {
  const clean = fileUrl.split("?")[0].replace(/\/$/, "");
  const slash = clean.lastIndexOf("/");
  return slash > "https://".length ? clean.slice(0, slash) : clean;
}

export function decodePath(value: string): string {
  try {
    return decodeURIComponent(value);
  } catch {
    return value;
  }
}

export function fileNameFromUrl(url: string): string {
  const clean = decodePath(url.split("?")[0].replace(/\/$/, ""));
  return clean.split("/").pop() || "document";
}

export const FOLDER_CONFLICT_BEHAVIOR = "rename";

export function assistantStamp(date = new Date()): string {
  const parts = new Intl.DateTimeFormat("en-CA", {
    timeZone: "America/New_York",
    year: "numeric",
    month: "2-digit",
    day: "2-digit",
    hour: "2-digit",
    minute: "2-digit",
    second: "2-digit",
    hourCycle: "h23",
  }).formatToParts(date);
  const pick = (type: string) => parts.find((part) => part.type === type)?.value ?? "";
  return `${pick("year")}-${pick("month")}-${pick("day")} ${pick("hour")}${pick("minute")}${pick("second")}`;
}

export function safeOutputName(baseName: string, stamp: string): string {
  const stem = baseName.replace(/\.[^.]+$/, "").replace(/[:/\\?*"<>|]/g, " ").replace(/\s+/g, " ").trim() || "document";
  const safeStamp = stamp.replace(/[:/\\?*"<>|]/g, "-");
  return `${stem} - assistant ${safeStamp}.docx`;
}

export function looksLikeSharePointOrOneDrive(url: string): boolean {
  return /^https:\/\/[^/]*(sharepoint\.com|onedrive\.live\.com|1drv\.ms)\//i.test(url.trim());
}

export type SharePointItemPath = {
  hostname: string;
  sitePath: string;
  libraryRelativePath: string;
};

/** Direct SharePoint path used when a sharing link returns 403. */
export function sharePointItemPath(url: string): SharePointItemPath | null {
  let parsed: URL;
  try {
    parsed = new URL(url);
  } catch {
    return null;
  }
  if (!/sharepoint\.com$/i.test(parsed.hostname)) return null;
  const id = parsed.searchParams.get("id");
  const rawPath = id || parsed.pathname;
  const decoded = decodePath(rawPath);
  const cleaned = decoded
    .replace(/^\/:[a-z]:\/r/i, "")
    .replace(/\/Forms\/[^/]+\.aspx$/i, "");
  const site = cleaned.match(/^(\/sites\/[^/]+)(\/.*)?$/i);
  if (!site) return null;
  let rest = (site[2] || "").replace(/^\/+/, "");
  rest = rest.replace(/^(Shared Documents|Documents)\//i, "");
  if (/^(Shared Documents|Documents)$/i.test(rest)) rest = "";
  return {
    hostname: parsed.hostname,
    sitePath: site[1],
    libraryRelativePath: rest,
  };
}

export function graphAccessMessage(status: number, detail: string): string {
  if (status === 403 || /accessDenied/i.test(detail)) {
    return "Microsoft Graph denied access to that shared item (403 accessDenied). Paste the folder’s direct SharePoint link, or open the folder from the firm library this account can already read.";
  }
  return `Microsoft Graph ${status}${detail ? `: ${detail}` : ""}`;
}
