import type { MailboxId } from "./types";

export const MAILBOXES: Record<
  MailboxId,
  { email: string; display: string; title: string }
> = {
  tejas: { email: "tejas@kapadialaw.com", display: "Tejas S. Kapadia, Esq.", title: "Founding Attorney" },
  support: { email: "support@kapadialaw.com", display: "Kapadia Law", title: "Law Offices of Tejas S. Kapadia, PC" },
  attorney: { email: "attorney@kapadialaw.com", display: "Michelle Ali, Esq.", title: "Associate" },
};

export function signatureHtml(mailbox: MailboxId): string {
  const who = MAILBOXES[mailbox];
  return `<table cellpadding="0" cellspacing="0" style="font-family:'Times New Roman',Times,serif;font-size:11pt;color:#1F2A44;margin-top:16px">
<tr><td style="border-top:2px solid #1F2A44;padding-top:8px">
<div style="font-size:13pt;font-weight:bold">${who.display}</div>
<div>${who.title}</div>
<div style="margin-top:6px">Law Offices of Tejas S. Kapadia, PC</div>
<div>29 Walter Hammond Place, Waldwick, NJ 07463</div>
<div>Tel (201) 632-1529 &nbsp;|&nbsp; Fax (201) 447-2922</div>
<div>${who.email} &nbsp;|&nbsp; kapadialaw.com</div>
</td></tr>
</table>`;
}

export function mailboxFromEmail(email: string): MailboxId {
  const lower = email.toLowerCase();
  if (lower.includes("attorney@")) return "attorney";
  if (lower.includes("support@")) return "support";
  return "tejas";
}
