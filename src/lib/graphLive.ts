"use client";

import { FIRM_HOSTNAME, FIRM_MAILBOXES, FIRM_SITES, type FirmSiteName } from "./firmConfig";
import { getAccessToken } from "./msalAuth";
import { listRowToMatter } from "./milestones";
import { isBlockedFolderName, containsSensitive, isSensitiveAttachmentName } from "./sensitive";
import { buildUnsentDraftPayload, type UnsentDraftInput } from "./draftMail";
import type { Matter, SampleEmail } from "./types";
import { sanitizeHtml, textToHtml } from "./sanitizeHtml";

const GRAPH = "https://graph.microsoft.com/v1.0";

async function graphFetch(kind: "mail" | "sharepoint", path: string, init: RequestInit = {}, write = false): Promise<Response> {
  const token = await getAccessToken(kind, write);
  const headers = new Headers(init.headers);
  headers.set("authorization", `Bearer ${token}`);
  const res = await fetch(path.startsWith("http") ? path : `${GRAPH}${path}`, { ...init, headers });
  return res;
}

async function graphJson<T>(kind: "mail" | "sharepoint", path: string, init: RequestInit = {}, write = false): Promise<T> {
  const res = await graphFetch(kind, path, init, write);
  if (!res.ok) {
    let detail = "";
    try {
      detail = ((await res.json()) as { error?: { message?: string } }).error?.message ?? "";
    } catch {
      /* ignore */
    }
    throw new Error(`Microsoft Graph ${res.status}${detail ? `: ${detail}` : ""}`);
  }
  if (res.status === 204) return {} as T;
  return (await res.json()) as T;
}

export async function signedInProfile(): Promise<{ mail: string; displayName: string }> {
  const me = await graphJson<{ mail?: string; userPrincipalName?: string; displayName?: string }>("mail", "/me?$select=mail,userPrincipalName,displayName");
  return { mail: (me.mail || me.userPrincipalName || "").toLowerCase(), displayName: me.displayName || "" };
}

function mailboxPath(mailbox: string): string {
  const lower = mailbox.toLowerCase();
  if (FIRM_MAILBOXES.includes(lower as (typeof FIRM_MAILBOXES)[number])) {
    return `/users/${encodeURIComponent(lower)}`;
  }
  return "/me";
}

function mapMessage(raw: Record<string, unknown>, mailbox: string): SampleEmail {
  const from = raw.from as { emailAddress?: { address?: string; name?: string } } | undefined;
  const to = ((raw.toRecipients as { emailAddress?: { address?: string } }[]) ?? []).map((r) => r.emailAddress?.address ?? "").filter(Boolean);
  const cc = ((raw.ccRecipients as { emailAddress?: { address?: string } }[]) ?? []).map((r) => r.emailAddress?.address ?? "").filter(Boolean);
  const body = raw.body as { content?: string; contentType?: string } | undefined;
  const html = body?.contentType?.toLowerCase() === "html" ? sanitizeHtml(body.content || "") : textToHtml(body?.content || "");
  const text = String(raw.bodyPreview || body?.content || "").replace(/<[^>]+>/g, " ");
  const attachments = ((raw.attachments as { id?: string; name?: string; size?: number; contentType?: string }[]) ?? []).map((a, i) => ({
    id: a.id || `att-${i}`,
    name: a.name || "attachment",
    sizeBytes: a.size ?? 0,
    contentType: a.contentType || "application/octet-stream",
  }));
  return {
    id: String(raw.id),
    folder: raw.isDraft ? "compose" : "inbox",
    from: from?.emailAddress?.address || mailbox,
    to,
    cc,
    subject: String(raw.subject || "(no subject)"),
    received: String(raw.receivedDateTime || raw.createdDateTime || ""),
    bodyText: text,
    bodyHtml: html,
    attachments,
    graphId: String(raw.id),
    mailbox,
    live: true,
  };
}

/** Read messages only. GET never changes read/unread state. */
export async function searchMatterEmails(query: string, mailbox: string): Promise<SampleEmail[]> {
  const q = query.trim();
  if (!q) return [];
  const path = `${mailboxPath(mailbox)}/messages?$search=${encodeURIComponent(`"${q}"`)}&$top=25&$select=id,subject,from,toRecipients,ccRecipients,receivedDateTime,bodyPreview,isDraft,hasAttachments`;
  const json = await graphJson<{ value?: Record<string, unknown>[] }>("mail", path, {
    headers: { ConsistencyLevel: "eventual" },
  });
  return (json.value ?? []).map((row) => mapMessage(row, mailbox));
}

export async function readEmail(mailbox: string, id: string): Promise<SampleEmail> {
  const path = `${mailboxPath(mailbox)}/messages/${encodeURIComponent(id)}?$select=id,subject,from,toRecipients,ccRecipients,receivedDateTime,body,bodyPreview,isDraft,hasAttachments&$expand=attachments($select=id,name,size,contentType)`;
  const raw = await graphJson<Record<string, unknown>>("mail", path);
  return mapMessage(raw, mailbox);
}

export async function downloadAttachment(mailbox: string, messageId: string, attachmentId: string): Promise<Uint8Array> {
  const res = await graphFetch(
    "mail",
    `${mailboxPath(mailbox)}/messages/${encodeURIComponent(messageId)}/attachments/${encodeURIComponent(attachmentId)}/$value`,
  );
  if (!res.ok) throw new Error(`Could not download the attachment (${res.status}).`);
  return new Uint8Array(await res.arrayBuffer());
}

const SMALL_ATTACHMENT_BYTES = 3 * 1024 * 1024;
const UPLOAD_CHUNK_BYTES = 320 * 1024 * 4;

function base64ToBytes(value: string): Uint8Array {
  const binary = atob(value);
  const bytes = new Uint8Array(binary.length);
  for (let i = 0; i < binary.length; i += 1) bytes[i] = binary.charCodeAt(i);
  return bytes;
}

async function attachBytesToDraft(messageId: string, name: string, contentType: string, bytes: Uint8Array): Promise<void> {
  if (bytes.length <= SMALL_ATTACHMENT_BYTES) {
    let binary = "";
    const chunk = 0x8000;
    for (let i = 0; i < bytes.length; i += chunk) binary += String.fromCharCode(...bytes.subarray(i, i + chunk));
    await graphJson("mail", `/me/messages/${encodeURIComponent(messageId)}/attachments`, {
      method: "POST",
      headers: { "content-type": "application/json" },
      body: JSON.stringify({
        "@odata.type": "#microsoft.graph.fileAttachment",
        name,
        contentType,
        contentBytes: btoa(binary),
      }),
    });
    return;
  }
  const session = await graphJson<{ uploadUrl?: string }>(
    "mail",
    `/me/messages/${encodeURIComponent(messageId)}/attachments/createUploadSession`,
    {
      method: "POST",
      headers: { "content-type": "application/json" },
      body: JSON.stringify({
        AttachmentItem: { attachmentType: "file", name, size: bytes.length, contentType },
      }),
    },
  );
  if (!session.uploadUrl) throw new Error(`Could not start the upload for ${name}.`);
  let start = 0;
  while (start < bytes.length) {
    const end = Math.min(start + UPLOAD_CHUNK_BYTES, bytes.length) - 1;
    const slice = bytes.subarray(start, end + 1);
    const res = await fetch(session.uploadUrl, {
      method: "PUT",
      headers: {
        "Content-Length": String(slice.length),
        "Content-Range": `bytes ${start}-${end}/${bytes.length}`,
      },
      body: new Blob([slice.buffer.slice(slice.byteOffset, slice.byteOffset + slice.byteLength) as ArrayBuffer]),
    });
    if (!res.ok) throw new Error(`Could not attach ${name} (${res.status}).`);
    start = end + 1;
  }
}

/** Creates an unsent draft. Never calls /send. */
export async function createUnsentDraft(input: UnsentDraftInput): Promise<{ id: string; webLink?: string }> {
  const payload = buildUnsentDraftPayload(input);
  const created = await graphJson<{ id: string; webLink?: string }>("mail", "/me/messages?$select=id,webLink,isDraft", {
    method: "POST",
    headers: { "content-type": "application/json" },
    body: JSON.stringify({
      subject: payload.subject,
      body: payload.body,
      toRecipients: payload.toRecipients,
      ccRecipients: payload.ccRecipients,
      isDraft: true,
    }),
  });
  for (const file of payload.attachments) {
    await attachBytesToDraft(created.id, file.name, file.contentType, base64ToBytes(file.contentBytes));
  }
  return created;
}

export type SharePointEntry = {
  id: string;
  name: string;
  folder: boolean;
  sizeBytes: number;
  driveId: string;
};

async function matterFolderId(matter: Matter, driveId: string): Promise<string | null> {
  const root = await graphJson<{ value?: { id: string; name: string; folder?: unknown }[] }>(
    "sharepoint",
    `/drives/${driveId}/root/children?$top=999&$select=id,name,folder`,
  );
  const matterFolder = (root.value ?? []).find((item) => item.folder && item.name.toLowerCase().startsWith(matter.number.toLowerCase()));
  return matterFolder?.id ?? null;
}

/** Lists files in a matter folder. Read only. Wire and bank folders are omitted. */
export async function listMatterSharePointEntries(matter: Matter, folder: string): Promise<SharePointEntry[]> {
  if (isBlockedFolderName(folder) || isBlockedFolderName(matter.folderName)) {
    throw new Error("Wire and bank folders are not used.");
  }
  const { driveId } = await resolveSite(matter.site);
  const matterId = await matterFolderId(matter, driveId);
  if (!matterId) return [];
  let parentId = matterId;
  if (folder) {
    const kids = await graphJson<{ value?: { id: string; name: string; folder?: unknown }[] }>(
      "sharepoint",
      `/drives/${driveId}/items/${matterId}/children?$top=200&$select=id,name,folder`,
    );
    const sub = (kids.value ?? []).find((item) => item.folder && item.name.toLowerCase() === folder.toLowerCase());
    if (!sub) return [];
    parentId = sub.id;
  }
  const files = await graphJson<{ value?: { id: string; name: string; size?: number; folder?: unknown }[] }>(
    "sharepoint",
    `/drives/${driveId}/items/${parentId}/children?$top=200&$select=id,name,size,folder`,
  );
  return (files.value ?? [])
    .filter((item) => !isBlockedFolderName(item.name) && !isSensitiveAttachmentName(item.name))
    .map((item) => ({
      id: item.id,
      name: item.name,
      folder: Boolean(item.folder),
      sizeBytes: item.size ?? 0,
      driveId,
    }));
}

export async function downloadSharePointEntry(entry: SharePointEntry): Promise<Uint8Array> {
  if (entry.folder) throw new Error("Choose a file, not a folder.");
  if (isSensitiveAttachmentName(entry.name) || containsSensitive(entry.name)) {
    throw new Error("Wire or bank files are never attached to email.");
  }
  const res = await graphFetch("sharepoint", `/drives/${entry.driveId}/items/${encodeURIComponent(entry.id)}/content`);
  if (!res.ok) throw new Error(`Could not download ${entry.name} (${res.status}).`);
  return new Uint8Array(await res.arrayBuffer());
}

async function resolveSite(site: FirmSiteName): Promise<{ siteId: string; driveId: string }> {
  const def = FIRM_SITES.find((s) => s.name === site);
  if (!def) throw new Error("Unknown SharePoint site");
  const info = await graphJson<{ id: string }>("sharepoint", `/sites/${FIRM_HOSTNAME}:${def.path}?$select=id`);
  const drives = await graphJson<{ value?: { id: string; name: string; driveType: string }[] }>(
    "sharepoint",
    `/sites/${info.id}/drives?$select=id,name,driveType`,
  );
  const libs = (drives.value ?? []).filter((d) => d.driveType === "documentLibrary");
  const pick = libs.find((d) => /^(documents|shared documents)$/i.test(d.name)) || libs[0];
  if (!pick) throw new Error(`No document library on ${site}.`);
  return { siteId: info.id, driveId: pick.id };
}

export async function loadSharePointMatters(): Promise<Matter[]> {
  const matters: Matter[] = [];
  for (const site of FIRM_SITES) {
    try {
      const info = await graphJson<{ id: string }>("sharepoint", `/sites/${FIRM_HOSTNAME}:${site.path}?$select=id`);
      const lists = await graphJson<{ value?: { id: string; displayName: string }[] }>(
        "sharepoint",
        `/sites/${info.id}/lists?$select=id,displayName&$top=200`,
      );
      const list = (lists.value ?? []).find((l) => l.displayName.toLowerCase() === site.list.toLowerCase());
      if (!list) continue;
      const items = await graphJson<{ value?: { fields?: Record<string, unknown> }[] }>(
        "sharepoint",
        `/sites/${info.id}/lists/${list.id}/items?$expand=fields&$top=500`,
      );
      for (const item of items.value ?? []) {
        const matter = listRowToMatter(item.fields ?? {}, site.name, site.kind);
        if (matter) matters.push(matter);
      }
    } catch {
      /* A missing list or permission on one site does not hide the others. */
    }
  }
  return matters;
}

export async function listMatterFolderFiles(matter: Matter, folder: string): Promise<string[]> {
  if (isBlockedFolderName(folder) || isBlockedFolderName(matter.folderName)) {
    throw new Error("Wire and bank folders are not used.");
  }
  const { driveId } = await resolveSite(matter.site);
  const root = await graphJson<{ value?: { id: string; name: string; folder?: unknown }[] }>(
    "sharepoint",
    `/drives/${driveId}/root/children?$top=999&$select=id,name,folder`,
  );
  const matterFolder = (root.value ?? []).find((item) => item.folder && item.name.toLowerCase().startsWith(matter.number.toLowerCase()));
  if (!matterFolder) return [];
  const kids = await graphJson<{ value?: { id: string; name: string; folder?: unknown }[] }>(
    "sharepoint",
    `/drives/${driveId}/items/${matterFolder.id}/children?$top=200&$select=id,name,folder`,
  );
  const sub = (kids.value ?? []).find((item) => item.folder && item.name.toLowerCase() === folder.toLowerCase());
  const parentId = sub?.id ?? matterFolder.id;
  const files = await graphJson<{ value?: { name: string; folder?: unknown }[] }>(
    "sharepoint",
    `/drives/${driveId}/items/${parentId}/children?$top=200&$select=name,folder`,
  );
  return (files.value ?? []).filter((f) => !f.folder).map((f) => f.name);
}

export async function uploadMatterFile(opts: {
  matter: Matter;
  folder: string;
  filename: string;
  bytes: Uint8Array;
  confirmDatedCopy: boolean;
}): Promise<{ name: string; webUrl?: string }> {
  if (isBlockedFolderName(opts.folder) || isBlockedFolderName(opts.filename) || isSensitiveAttachmentName(opts.filename)) {
    throw new Error("Wire, bank, and Social Security files are never saved by this add-in.");
  }
  if (containsSensitive(opts.filename)) {
    throw new Error("Wire or bank details are never saved to SharePoint from this add-in.");
  }
  const existing = await listMatterFolderFiles(opts.matter, opts.folder);
  let name = opts.filename;
  if (existing.some((n) => n.toLowerCase() === name.toLowerCase())) {
    if (!opts.confirmDatedCopy) {
      throw new Error(`"${name}" is already in this SharePoint folder. Confirm a dated copy before saving. Existing files are never overwritten.`);
    }
    const stamp = new Date().toISOString().slice(0, 10);
    name = name.replace(/(\.[^.]+)?$/, `-${stamp}$1`);
  }
  const { driveId } = await resolveSite(opts.matter.site);
  const root = await graphJson<{ value?: { id: string; name: string; folder?: unknown }[] }>(
    "sharepoint",
    `/drives/${driveId}/root/children?$top=999&$select=id,name,folder`,
  );
  let matterFolder = (root.value ?? []).find((item) => item.folder && item.name.toLowerCase().startsWith(opts.matter.number.toLowerCase()));
  if (!matterFolder) {
    matterFolder = await graphJson<{ id: string; name: string }>(
      "sharepoint",
      `/drives/${driveId}/root/children`,
      {
        method: "POST",
        headers: { "content-type": "application/json" },
        body: JSON.stringify({ name: opts.matter.folderName || opts.matter.number, folder: {}, "@microsoft.graph.conflictBehavior": "fail" }),
      },
      true,
    );
  }
  const kids = await graphJson<{ value?: { id: string; name: string; folder?: unknown }[] }>(
    "sharepoint",
    `/drives/${driveId}/items/${matterFolder.id}/children?$top=200&$select=id,name,folder`,
  );
  let sub = (kids.value ?? []).find((item) => item.folder && item.name.toLowerCase() === opts.folder.toLowerCase());
  if (!sub) {
    sub = await graphJson<{ id: string; name: string }>(
      "sharepoint",
      `/drives/${driveId}/items/${matterFolder.id}/children`,
      {
        method: "POST",
        headers: { "content-type": "application/json" },
        body: JSON.stringify({ name: opts.folder, folder: {}, "@microsoft.graph.conflictBehavior": "fail" }),
      },
      true,
    );
  }
  const encoded = encodeURIComponent(name);
  const uploaded = await graphJson<{ name: string; webUrl?: string }>(
    "sharepoint",
    `/drives/${driveId}/items/${sub.id}:/${encoded}:/content?@microsoft.graph.conflictBehavior=fail`,
    {
      method: "PUT",
      headers: { "content-type": "application/octet-stream" },
      body: new Blob([opts.bytes.buffer.slice(opts.bytes.byteOffset, opts.bytes.byteOffset + opts.bytes.byteLength) as ArrayBuffer]),
    },
    true,
  );
  return uploaded;
}
