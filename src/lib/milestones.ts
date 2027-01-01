import type { Contact, Matter, PracticeArea } from "./types";
import type { FirmSiteName } from "./firmConfig";

const YEAR = /^(19|20)\d{2}$/;

export function parseMatterNumber(title: string): string | null {
  const s = String(title || "").trim();
  const lead = s.match(/^#?(\d{3,5})\b/);
  const trail = !lead && s.match(/(?:^|[^\d])(\d{3,5})\s*$/);
  const raw = lead ? lead[1] : trail ? trail[1] : null;
  if (!raw || YEAR.test(raw)) return null;
  return raw;
}

function pick(fields: Record<string, unknown>, keys: string[]): string {
  for (const key of keys) {
    const value = fields[key];
    if (value == null || value === "") continue;
    if (typeof value === "object" && value && "Url" in (value as object)) {
      return String((value as { Url?: string }).Url ?? "");
    }
    return String(value);
  }
  return "";
}

function formatDate(value: string): string | undefined {
  if (!value) return undefined;
  if (/^\d{4}-\d{2}-\d{2}/.test(value)) {
    const d = new Date(value);
    if (!Number.isNaN(d.getTime())) {
      return d.toLocaleDateString("en-US", { month: "long", day: "numeric", year: "numeric", timeZone: "America/New_York" });
    }
  }
  return value;
}

function practiceForSite(site: FirmSiteName): PracticeArea {
  if (site === "Lease") return "lease";
  if (site === "EstateProbate") return "estate";
  if (site === "Litigation") return "litigation";
  return "real-estate";
}

const EMAIL_RE = /[A-Z0-9._%+-]+@[A-Z0-9.-]+\.[A-Z]{2,}/gi;

function emailsIn(value: unknown): string[] {
  if (value == null) return [];
  const text = typeof value === "object" ? JSON.stringify(value) : String(value);
  return [...text.matchAll(EMAIL_RE)].map((match) => match[0].toLowerCase());
}

function roleForField(key: string): Contact["role"] {
  const name = key.toLowerCase();
  if (name.includes("oppos") || name.includes("otherattorney") || name.includes("sellerattorney") || name.includes("buyerattorney")) return "opposing";
  if (name.includes("realtor") || name.includes("agent") || name.includes("broker")) return "realtor";
  if (name.includes("title")) return "title";
  if (name.includes("lender") || name.includes("mortgage") || name.includes("bank")) return "lender";
  if (name.includes("client")) return "client";
  return "other";
}

function contactsFrom(fields: Record<string, unknown>): Contact[] {
  const contacts: Contact[] = [];
  const seen = new Set<string>();
  const client = pick(fields, ["ClientName", "ClientNames", "Client"]);
  const opposing = pick(fields, ["OtherAttorney", "OpposingAttorney"]);
  for (const [key, value] of Object.entries(fields)) {
    for (const email of emailsIn(value)) {
      if (seen.has(email)) continue;
      seen.add(email);
      const role = roleForField(key);
      const name = role === "client" ? client || email : role === "opposing" ? opposing || email : email;
      contacts.push({ role, name, email });
    }
  }
  if (client && !contacts.some((contact) => contact.role === "client")) {
    contacts.push({ role: "client", name: client, email: "" });
  }
  if (opposing && !contacts.some((contact) => contact.role === "opposing")) {
    contacts.push({ role: "opposing", name: opposing, email: "" });
  }
  return contacts;
}

export function listRowToMatter(
  fields: Record<string, unknown>,
  site: FirmSiteName,
  kind: "milestones" | "generic",
): Matter | null {
  const title = pick(fields, ["Title", "LinkTitle"]);
  const number = parseMatterNumber(title) || pick(fields, ["MatterNumber", "MatterNo", "Matter_x0023_"]);
  if (!number) return null;
  const folderUrl = pick(fields, ["FolderLink", "Folder", "Folder_x0020_Link"]);
  const client = pick(fields, ["ClientName", "ClientNames", "Client"]) || title;
  const address = pick(fields, ["PropertyAddress", "Premises", "Address"]);
  const folderDesc =
    typeof fields.FolderLink === "object" && fields.FolderLink
      ? String((fields.FolderLink as { Description?: string }).Description ?? "")
      : "";
  const addrFromLink = (folderDesc.match(/—\s*(.+?)(\s*\(\$[\d,]+\))?$/) || [])[1] || "";
  const practice = practiceForSite(site);
  const dates =
    kind === "milestones"
      ? {
          arConcluded: formatDate(pick(fields, ["Date"])),
          deposit: formatDate(pick(fields, ["Date_x002d_Deposit"])),
          inspections: formatDate(pick(fields, ["Date_x002d_Inspection"])),
          mortgageCommitment: formatDate(pick(fields, ["Date_x002d_MortgageCommitment", "MortgageCommitment"])),
          estimatedClosing: formatDate(pick(fields, ["Date_x002d_Closing"])),
        }
      : {
          signing: formatDate(pick(fields, ["Date_x0020__x002d__x0020_Signing"])),
          estimatedClosing: formatDate(pick(fields, ["Date_x0020__x002d__x0020_Closing", "Date_x002d_Closing", "NextCourtDate"])),
        };
  const statusParts = [
    pick(fields, ["Completed", "Status"]),
    pick(fields, ["InsCompleted"]),
    pick(fields, ["Deposit"]),
    pick(fields, ["Closing"]),
  ].filter(Boolean);
  return {
    number: String(number),
    title: title || `${number} — ${client}`,
    practice,
    side: practice === "estate" ? "estate" : practice === "lease" ? "landlord" : practice === "litigation" ? "planning" : "buyer",
    status: statusParts.join("; ") || "Open",
    site,
    folderName: title || String(number),
    sharePointUrl: folderUrl || `https://kapadialaw.sharepoint.com/sites/${site}/Shared%20Documents/${encodeURIComponent(title || String(number))}`,
    practicePantherUrl: "",
    practicePantherId: "",
    dates,
    contacts: contactsFrom(fields),
    fields: {
      clientNames: client,
      propertyAddress: address || addrFromLink || "N/A",
      block: pick(fields, ["Block"]) || "N/A",
      lot: pick(fields, ["Lot"]) || "N/A",
      purchasePrice: pick(fields, ["PurchasePrice", "Price"]) || "N/A",
      deposit: pick(fields, ["DepositAmount"]) || "N/A",
      closingDate: dates.estimatedClosing || "N/A",
      opposingCounsel: pick(fields, ["OtherAttorney", "OpposingAttorney"]) || "N/A",
      titleCompany: pick(fields, ["TitleCompany"]) || "N/A",
      municipality: pick(fields, ["Municipality"]) || "N/A",
      county: pick(fields, ["County"]) || "N/A",
      lender: pick(fields, ["Lender", "LenderName", "MortgageLender"]) || "N/A",
      realtors: pick(fields, ["Realtor", "Realtors", "RealtorName", "Agent"]) || "N/A",
    },
    events: [],
    existingFiles: {},
    source: "sharepoint",
  };
}
