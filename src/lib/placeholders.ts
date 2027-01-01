import type { Matter, MatterFields } from "./types";
import { escapeHtml } from "./sanitizeHtml";

export const PLACEHOLDER_MAP: { token: string; field: keyof MatterFields | "matterNumber" }[] = [
  { token: "[CLIENT NAME]", field: "clientNames" },
  { token: "[CLIENT NAMES]", field: "clientNames" },
  { token: "[PROPERTY ADDRESS]", field: "propertyAddress" },
  { token: "[BLOCK]", field: "block" },
  { token: "[LOT]", field: "lot" },
  { token: "[PURCHASE PRICE]", field: "purchasePrice" },
  { token: "[DEPOSIT]", field: "deposit" },
  { token: "[CLOSING DATE]", field: "closingDate" },
  { token: "[OPPOSING COUNSEL]", field: "opposingCounsel" },
  { token: "[TITLE COMPANY]", field: "titleCompany" },
  { token: "[MUNICIPALITY]", field: "municipality" },
  { token: "[COUNTY]", field: "county" },
  { token: "[MATTER NUMBER]", field: "matterNumber" },
  { token: "[PREGNANCY CLAUSE]", field: "clientNames" },
];

const PREGNANCY =
  "If I am pregnant at the time a decision is to be made under this Advance Directive, I direct that my health care representative and attending physician consider both my wishes and the likelihood of a live birth, consistent with my written instructions in this document.";

export function fillPlaceholders(html: string, matter: Matter): { html: string; filled: string[]; remaining: string[] } {
  let next = html;
  const filled: string[] = [];
  for (const { token, field } of PLACEHOLDER_MAP) {
    if (!next.includes(token)) continue;
    const value = token === "[PREGNANCY CLAUSE]" ? PREGNANCY : field === "matterNumber" ? matter.number : matter.fields[field];
    if (!value || value === "N/A") continue;
    next = next.split(token).join(escapeHtml(value));
    filled.push(token);
  }
  const remaining = remainingBlanks(next);
  if (remaining.length) {
    next = highlightBlanks(next);
  }
  return { html: next, filled, remaining };
}

export function remainingBlanks(html: string): string[] {
  const text = html.replace(/<[^>]+>/g, " ");
  const found = text.match(/\[[^\]]+\]|\bTBD\b/gi) ?? [];
  return [...new Set(found)];
}

export function highlightBlanks(html: string): string {
  return html.replace(/(\[[^\]]+\]|\bTBD\b)/gi, '<span style="background:yellow">$1</span>');
}

export function stripHighlights(html: string): string {
  return html
    .replace(/<span[^>]*background(?:-color)?:\s*(?:yellow|#ff0|#ffff00)[^>]*>([\s\S]*?)<\/span>/gi, "$1")
    .replace(/background(?:-color)?:\s*(?:yellow|#ff0|#ffff00);?/gi, "");
}
