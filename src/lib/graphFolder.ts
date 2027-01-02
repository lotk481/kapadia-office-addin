"use client";

import { getAccessToken } from "./msalAuth";
import { FIRM_HOSTNAME, FIRM_SITES, type FirmSiteName } from "./firmConfig";
import { encodeShareId, fileNameFromUrl, FOLDER_CONFLICT_BEHAVIOR, graphAccessMessage, parentFolderUrl, sharePointItemPath } from "./folderLink";
import { extractDriveFileText } from "./fileText";
import { validateDocx } from "./highlightDocx";

const GRAPH = "https://graph.microsoft.com/v1.0";

export type DriveEntry = {
  id: string;
  name: string;
  folder: boolean;
  webUrl: string;
  driveId: string;
};

async function graph(path: string, init: RequestInit = {}, write = false): Promise<Response> {
  const token = await getAccessToken("sharepoint", write);
  const headers = new Headers(init.headers);
  headers.set("authorization", `Bearer ${token}`);
  return fetch(path.startsWith("http") ? path : `${GRAPH}${path}`, { ...init, headers });
}

async function graphJson<T>(path: string, init: RequestInit = {}, write = false): Promise<T> {
  const response = await graph(path, init, write);
  if (!response.ok) {
    let detail = "";
    try {
      detail = ((await response.json()) as { error?: { message?: string } }).error?.message ?? "";
    } catch {
      /* The status is enough when Graph returns no message. */
    }
    throw new Error(graphAccessMessage(response.status, detail));
  }
  return (await response.json()) as T;
}

type GraphDriveItem = {
  id: string;
  name: string;
  webUrl?: string;
  folder?: unknown;
  parentReference?: { driveId?: string; path?: string };
};

function asDriveEntry(item: GraphDriveItem, url: string): DriveEntry & { parentUrl: string } {
  const driveId = item.parentReference?.driveId;
  if (!driveId) throw new Error("That link did not resolve to a SharePoint or OneDrive item.");
  return {
    id: item.id,
    name: item.name,
    folder: Boolean(item.folder),
    webUrl: item.webUrl || url,
    driveId,
    parentUrl: item.folder ? item.webUrl || url : parentFolderUrl(item.webUrl || url),
  };
}

async function resolveByLibraryPath(url: string): Promise<DriveEntry & { parentUrl: string }> {
  const parsed = sharePointItemPath(url);
  if (!parsed) {
    throw new Error(graphAccessMessage(403, "accessDenied"));
  }
  const site = await graphJson<{ id: string }>(
    `/sites/${parsed.hostname}:${parsed.sitePath}?$select=id`,
  );
  const encodedPath = parsed.libraryRelativePath
    .split("/")
    .filter(Boolean)
    .map((part) => encodeURIComponent(part))
    .join("/");
  const itemPath = encodedPath
    ? `/sites/${site.id}/drive/root:/${encodedPath}?$select=id,name,webUrl,folder,parentReference`
    : `/sites/${site.id}/drive/root?$select=id,name,webUrl,folder,parentReference`;
  const item = await graphJson<GraphDriveItem>(itemPath);
  return asDriveEntry(item, url);
}

async function resolveViaShare(url: string): Promise<DriveEntry & { parentUrl: string }> {
  const item = await graphJson<GraphDriveItem>(
    `/shares/${encodeShareId(url)}/driveItem?$select=id,name,webUrl,folder,parentReference`,
  );
  return asDriveEntry(item, url);
}

export async function resolveDriveItem(url: string): Promise<DriveEntry & { parentUrl: string }> {
  if (sharePointItemPath(url)) {
    try {
      return await resolveByLibraryPath(url);
    } catch {
      /* A direct library path can fail for a sharing link. The shares endpoint is the fallback. */
    }
  }
  try {
    return await resolveViaShare(url);
  } catch (error) {
    const message = error instanceof Error ? error.message : "";
    if (!/403|accessDenied/i.test(message)) throw error;
    try {
      return await resolveByLibraryPath(url);
    } catch (fallbackError) {
      const fallbackMessage = fallbackError instanceof Error ? fallbackError.message : "";
      if (/403|accessDenied|denied access/i.test(fallbackMessage)) {
        throw new Error(graphAccessMessage(403, "accessDenied"));
      }
      throw fallbackError instanceof Error ? fallbackError : new Error(graphAccessMessage(403, "accessDenied"));
    }
  }
}

/** Reference folders are optional. A missing Templates folder or a denied share does not stop the chosen folder. */
export async function resolveOptionalDriveItem(url: string): Promise<(DriveEntry & { parentUrl: string }) | null> {
  try {
    return await resolveDriveItem(url);
  } catch (error) {
    const message = error instanceof Error ? error.message : "";
    if (/403|404|accessDenied|denied access|not found/i.test(message)) return null;
    return null;
  }
}

export async function listLibraryRoot(site: FirmSiteName): Promise<{ driveId: string; rootId: string; name: string }> {
  const def = FIRM_SITES.find((item) => item.name === site);
  if (!def) throw new Error(`Unknown SharePoint library ${site}.`);
  const info = await graphJson<{ id: string }>(`/sites/${FIRM_HOSTNAME}:${def.path}?$select=id`);
  const root = await graphJson<{ id: string; name?: string; parentReference?: { driveId?: string } }>(
    `/sites/${info.id}/drive/root?$select=id,name,parentReference`,
  );
  const driveId = root.parentReference?.driveId;
  if (!driveId) throw new Error(`Could not open the ${site} library.`);
  return { driveId, rootId: root.id, name: site };
}

export async function getDriveParent(driveId: string, itemId: string): Promise<DriveEntry | null> {
  const item = await graphJson<{ id: string; name: string; webUrl?: string; folder?: unknown; parentReference?: { id?: string; driveId?: string } }>(
    `/drives/${driveId}/items/${itemId}?$select=id,name,webUrl,folder,parentReference`,
  );
  const parentId = item.parentReference?.id;
  if (!parentId) return null;
  return { id: parentId, name: "Parent", folder: true, webUrl: "", driveId: item.parentReference?.driveId || driveId };
}

export async function listDriveChildren(driveId: string, itemId: string): Promise<DriveEntry[]> {
  const json = await graphJson<{ value?: { id: string; name: string; webUrl?: string; folder?: unknown }[] }>(
    `/drives/${driveId}/items/${itemId}/children?$top=200&$select=id,name,webUrl,folder`,
  );
  return (json.value ?? []).map((item) => ({
    id: item.id,
    name: item.name,
    folder: Boolean(item.folder),
    webUrl: item.webUrl || "",
    driveId,
  }));
}

export async function readDriveFileText(driveId: string, itemId: string, name: string): Promise<string> {
  const response = await graph(`/drives/${driveId}/items/${itemId}/content`);
  if (!response.ok) {
    throw new Error(response.status === 403 ? graphAccessMessage(403, "accessDenied") : `Could not read ${name} (${response.status}).`);
  }
  const buffer = await response.arrayBuffer();
  return extractDriveFileText(name, buffer);
}

export async function createFolderFile(opts: {
  driveId: string;
  folderId: string;
  filename: string;
  bytes: Uint8Array;
}): Promise<{ name: string; webUrl?: string }> {
  if (/[:/\\?*"<>|]/.test(opts.filename)) throw new Error("The new file name cannot contain a colon or other reserved character.");
  await validateDocx(opts.bytes);
  const encoded = encodeURIComponent(opts.filename);
  const response = await graph(
    `/drives/${opts.driveId}/items/${opts.folderId}:/${encoded}:/content?@microsoft.graph.conflictBehavior=${FOLDER_CONFLICT_BEHAVIOR}`,
    {
      method: "PUT",
      headers: { "content-type": "application/vnd.openxmlformats-officedocument.wordprocessingml.document" },
      body: new Blob([opts.bytes.buffer.slice(opts.bytes.byteOffset, opts.bytes.byteOffset + opts.bytes.byteLength) as ArrayBuffer]),
    },
    true,
  );
  if (!response.ok) {
    throw new Error(response.status === 403 ? graphAccessMessage(403, "accessDenied") : `Could not save ${opts.filename} to SharePoint (${response.status}).`);
  }
  return (await response.json()) as { name: string; webUrl?: string };
}

export function currentDocumentUrl(): string {
  if (typeof window === "undefined") return "";
  return window.Office?.context?.document?.url || "";
}

export function folderUrlForDocument(documentUrl: string): string {
  if (!documentUrl) return "";
  return parentFolderUrl(documentUrl);
}

export { fileNameFromUrl };
