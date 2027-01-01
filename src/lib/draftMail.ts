import { containsSensitive } from "./sensitive";
import { isConsumerAccount, isFirmMailbox } from "./firmConfig";

export interface DraftAttachment {
  name: string;
  contentType: string;
  contentBytes: string;
}

export interface UnsentDraftInput {
  fromMailbox: string;
  to: string[];
  cc: string[];
  subject: string;
  html: string;
  attachments: DraftAttachment[];
}

export interface GraphDraftPayload {
  subject: string;
  body: { contentType: "HTML"; content: string };
  toRecipients: { emailAddress: { address: string } }[];
  ccRecipients: { emailAddress: { address: string } }[];
  attachments: {
    "@odata.type": "#microsoft.graph.fileAttachment";
    name: string;
    contentType: string;
    contentBytes: string;
  }[];
}

const ASSOCIATE = /associate@kapadialaw\.com/i;

export function assertUnsentDraftSafe(input: UnsentDraftInput): void {
  if (isConsumerAccount(input.fromMailbox)) {
    throw new Error("Personal Outlook.com accounts are not used. Sign in with a firm Microsoft 365 mailbox.");
  }
  if (!isFirmMailbox(input.fromMailbox) && !input.fromMailbox.toLowerCase().endsWith("@kapadialaw.com")) {
    throw new Error("Drafts are created only from a kapadialaw.com mailbox.");
  }
  const recipients = [...input.to, ...input.cc];
  if (recipients.some((r) => ASSOCIATE.test(r))) {
    throw new Error("associate@ is never copied on firm drafts.");
  }
  if (containsSensitive(`${input.subject}\n${input.html}`)) {
    throw new Error("Wire, bank, or Social Security details are never placed in email.");
  }
  if (input.attachments.some((a) => containsSensitive(a.name))) {
    throw new Error("Wire or bank attachments are never placed in email.");
  }
}

/** Graph POST /me/messages creates an unsent draft. This payload never includes a send action. */
export function buildUnsentDraftPayload(input: UnsentDraftInput): GraphDraftPayload {
  assertUnsentDraftSafe(input);
  return {
    subject: input.subject,
    body: { contentType: "HTML", content: input.html },
    toRecipients: input.to.filter(Boolean).map((address) => ({ emailAddress: { address } })),
    ccRecipients: input.cc.filter((address) => address && !ASSOCIATE.test(address)).map((address) => ({ emailAddress: { address } })),
    attachments: input.attachments.map((file) => ({
      "@odata.type": "#microsoft.graph.fileAttachment",
      name: file.name,
      contentType: file.contentType,
      contentBytes: file.contentBytes,
    })),
  };
}

export function contentTypeForName(name: string): string {
  const lower = name.toLowerCase();
  if (lower.endsWith(".pdf")) return "application/pdf";
  if (lower.endsWith(".docx")) return "application/vnd.openxmlformats-officedocument.wordprocessingml.document";
  if (lower.endsWith(".doc")) return "application/msword";
  if (lower.endsWith(".xlsx")) return "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet";
  if (lower.endsWith(".png")) return "image/png";
  if (lower.endsWith(".jpg") || lower.endsWith(".jpeg")) return "image/jpeg";
  return "application/octet-stream";
}

export function bytesToBase64(bytes: Uint8Array): string {
  let binary = "";
  const chunk = 0x8000;
  for (let i = 0; i < bytes.length; i += chunk) {
    binary += String.fromCharCode(...bytes.subarray(i, i + chunk));
  }
  return btoa(binary);
}
