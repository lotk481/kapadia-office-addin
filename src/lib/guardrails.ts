import { MAX_ATTACHMENT_BYTES, type GuardrailFinding } from "./types";
import { containsSensitive, isSensitiveAttachmentName } from "./sensitive";

export interface ComposeScanInput {
  subject: string;
  bodyText: string;
  bodyHtml: string;
  to: string[];
  cc: string[];
  attachments: { name: string; sizeBytes: number }[];
}

const PLACEHOLDER = /\[(?:INSERT|TBD|[A-Z][A-Z0-9 /&'-]{1,40})\]|\bTBD\b/i;
const YELLOW = /background(?:-color)?:\s*(?:yellow|#ff0|#ffff00|#fff2cc|#ffff99)|hilite|mark\b/i;
const ATTACHED_WORD = /\b(attached|enclosed|attachment|enclosing)\b/i;
const UNINTENDED_CC = /associate@kapadialaw\.com/i;

export function scanCompose(input: ComposeScanInput): GuardrailFinding[] {
  const findings: GuardrailFinding[] = [];
  const combined = `${input.subject}\n${input.bodyText}\n${input.bodyHtml}`;

  if (YELLOW.test(input.bodyHtml) || YELLOW.test(input.subject)) {
    findings.push({
      id: "yellow",
      severity: "block",
      title: "Yellow highlight still in the draft",
      detail: "Remove yellow highlighting before sending. Highlighted text usually marks an unfinished edit.",
    });
  }

  if (PLACEHOLDER.test(combined)) {
    findings.push({
      id: "placeholder",
      severity: "block",
      title: "Unfilled placeholder or TBD",
      detail: "The subject or body still contains [INSERT], TBD, or another bracketed blank.",
    });
  }

  const total = input.attachments.reduce((sum, a) => sum + a.sizeBytes, 0);
  if (total > MAX_ATTACHMENT_BYTES) {
    findings.push({
      id: "size",
      severity: "block",
      title: "Attachments exceed 25 MB",
      detail: `Total attachment size is ${(total / (1024 * 1024)).toFixed(1)} MB. Gmail recipients often reject mail over 25 MB. Compress or send a SharePoint link.`,
    });
  }

  if (ATTACHED_WORD.test(combined) && input.attachments.length === 0) {
    findings.push({
      id: "missing-attach",
      severity: "block",
      title: "Message mentions an attachment, but none is attached",
      detail: "The draft says attached or enclosed, and the attachment list is empty.",
    });
  }

  const recipients = [...input.to, ...input.cc];
  if (recipients.some((r) => UNINTENDED_CC.test(r))) {
    findings.push({
      id: "cc-associate",
      severity: "block",
      title: "associate@ is on this message",
      detail: "Never CC associate@. Remove that address before creating or sending the draft.",
    });
  }

  if (containsSensitive(combined) || input.attachments.some((a) => isSensitiveAttachmentName(a.name))) {
    findings.push({
      id: "wire-details",
      severity: "block",
      title: "Wire, bank, or Social Security details",
      detail: "Wire and bank details are never placed in email or PracticePanther. Remove them before creating a draft.",
    });
  }

  return findings;
}

export function formatBytes(n: number): string {
  if (n >= 1024 * 1024) return `${(n / (1024 * 1024)).toFixed(1)} MB`;
  if (n >= 1024) return `${(n / 1024).toFixed(0)} KB`;
  return `${n} B`;
}
