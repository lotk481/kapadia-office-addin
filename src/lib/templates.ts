import type { MailboxId, Matter } from "./types";
import { escapeHtml } from "./sanitizeHtml";
import { signatureHtml } from "./signatures";

export const TEMPLATE_IDS = [
  "buyer-ar-explanation",
  "seller-ar-explanation",
  "seller-ar-conclusion",
  "buyer-next-steps",
  "inspection-follow-up",
  "closing-docs",
] as const;

export type TemplateId = (typeof TEMPLATE_IDS)[number];

export const TEMPLATE_LABELS: Record<TemplateId, string> = {
  "buyer-ar-explanation": "Buyer AR Explanation",
  "seller-ar-explanation": "Seller AR Explanation",
  "seller-ar-conclusion": "Seller AR Conclusion",
  "buyer-next-steps": "Buyer Next Steps",
  "inspection-follow-up": "Inspection Response Follow-up",
  "closing-docs": "Closing Docs",
};

function wrap(body: string, mailbox: MailboxId): string {
  return `<div style="font-family:'Times New Roman',Times,serif;font-size:11pt;color:#1a1a1a;line-height:1.45">${body}${signatureHtml(mailbox)}</div>`;
}

export function buildTemplate(id: TemplateId, matter: Matter, mailbox: MailboxId): { subject: string; html: string } {
  const f = {
    clientNames: escapeHtml(matter.fields.clientNames),
    propertyAddress: escapeHtml(matter.fields.propertyAddress),
    purchasePrice: escapeHtml(matter.fields.purchasePrice),
    deposit: escapeHtml(matter.fields.deposit),
    closingDate: escapeHtml(matter.fields.closingDate),
    opposingCounsel: escapeHtml(matter.fields.opposingCounsel),
    titleCompany: escapeHtml(matter.fields.titleCompany),
  };
  const n = escapeHtml(matter.number);
  const dates = {
    deposit: escapeHtml(matter.dates.deposit ?? matter.fields.deposit),
    inspections: escapeHtml(matter.dates.inspections ?? "to be scheduled"),
    mortgageCommitment: escapeHtml(matter.dates.mortgageCommitment ?? "see contract"),
    estimatedClosing: escapeHtml(matter.dates.estimatedClosing ?? matter.fields.closingDate),
  };
  switch (id) {
    case "buyer-ar-explanation":
      return {
        subject: `${matter.number} — Attorney Review Explanation — ${matter.fields.propertyAddress}`,
        html: wrap(
          `<p>Dear ${f.clientNames},</p>
<p>Thank you for retaining our office in connection with your purchase of ${f.propertyAddress}. In New Jersey, when a realtor prepares the contract, there is a three-business-day attorney review period. During that time, either attorney may propose changes or disapprove the contract.</p>
<p>We will review the contract, prepare a buyer rider if appropriate, and communicate with seller's counsel (${f.opposingCounsel}). Please send us the fully signed contract, your mortgage contact, and any questions you have about the terms.</p>
<p>The purchase price is ${f.purchasePrice}. The contract deposit is ${f.deposit}.</p>`,
          mailbox,
        ),
      };
    case "seller-ar-explanation":
      return {
        subject: `${matter.number} — Seller Attorney Review — ${matter.fields.propertyAddress}`,
        html: wrap(
          `<p>Dear ${f.clientNames},</p>
<p>We received the contract for the sale of ${f.propertyAddress}. During attorney review we will review the price (${f.purchasePrice}), deposit (${f.deposit}), closing date, and buyer contingencies, and we will send a seller rider to buyer's counsel (${f.opposingCounsel}) if changes are needed.</p>
<p>Please send any leases, surveys, municipal certificates, or open permits in your possession, and let us know your preferred closing window. The estimated closing date on the contract is ${f.closingDate}.</p>`,
          mailbox,
        ),
      };
    case "seller-ar-conclusion":
      return {
        subject: `${matter.number} — Attorney Review Concluded — ${matter.fields.propertyAddress}`,
        html: wrap(
          `<p>Dear ${f.clientNames},</p>
<p>Attorney review has concluded on the sale of ${f.propertyAddress}. The contract is now binding, subject to the remaining contingencies in the contract and rider.</p>
<p>Next, the buyer will typically complete inspections. Title will be examined by ${f.titleCompany}. Please continue to forward any municipal notices to our office. Estimated closing remains ${f.closingDate}.</p>`,
          mailbox,
        ),
      };
    case "buyer-next-steps":
      return {
        subject: `${matter.number} — Next Steps After Attorney Review — ${matter.fields.propertyAddress}`,
        html: wrap(
          `<p>Dear ${f.clientNames},</p>
<p>Attorney review has concluded for ${f.propertyAddress}. Please keep the following dates in mind:</p>
<ul>
<li>Deposit: ${dates.deposit}</li>
<li>Inspections: ${dates.inspections}</li>
<li>Mortgage commitment: ${dates.mortgageCommitment}</li>
<li>Estimated closing: ${dates.estimatedClosing}</li>
</ul>
<p>Please schedule the home inspection promptly and copy our office on the report. Your lender is copied on financing deadlines. Title will be handled by ${f.titleCompany}.</p>`,
          mailbox,
        ),
      };
    case "inspection-follow-up":
      return {
        subject: `${matter.number} — Inspection Follow-up — ${matter.fields.propertyAddress}`,
        html: wrap(
          `<p>Counsel,</p>
<p>We represent the ${matter.side === "seller" ? "Seller" : "Buyer"} in the ${f.propertyAddress} transaction (Matter ${n}). We received the inspection report and will send our written inspection response under separate cover.</p>
<p>Please confirm that your clients have the report and advise of any scheduling constraints for a re-inspection. We remain available to discuss a repair agreement or credit.</p>`,
          mailbox,
        ),
      };
    case "closing-docs":
      return {
        subject: `${matter.number} — Closing Documents — ${matter.fields.propertyAddress}`,
        html: wrap(
          `<p>Dear ${f.clientNames},</p>
<p>Closing for ${f.propertyAddress} is estimated for ${f.closingDate}. ${f.titleCompany} will circulate the settlement figures. Please bring photo identification to closing.</p>
<p>If you are obtaining a mortgage, please confirm that your lender has issued clear-to-close. Contact our office with any questions about the closing statement before the closing date.</p>`,
          mailbox,
        ),
      };
  }
}
