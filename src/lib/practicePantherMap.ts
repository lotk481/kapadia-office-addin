import type { Contact, ContactRole, Matter, MatterEvent, PracticeArea } from "./types";

export interface PpCustomField {
  custom_field_ref?: { id?: string; label?: string; value_type?: string };
  value_string?: string | null;
  value_number?: number | null;
  value_date_time?: string | null;
  value_boolean?: boolean | null;
}

export interface PpMatter {
  id: string;
  number?: number | string | null;
  display_name?: string | null;
  name?: string | null;
  notes?: string | null;
  status?: string | null;
  account_ref?: { id?: string; display_name?: string | null } | null;
  custom_field_values?: PpCustomField[] | null;
}

export interface PpRelationship {
  id: string;
  name?: string | null;
  contact_ref?: {
    id?: string;
    display_name?: string | null;
    account_ref?: { display_name?: string | null } | null;
  } | null;
}

export interface PpContact {
  id: string;
  display_name?: string | null;
  email?: string | null;
  phone_mobile?: string | null;
  phone_work?: string | null;
  phone_home?: string | null;
}

export interface PpEvent {
  id: string;
  subject?: string | null;
  location?: string | null;
  start_date_time?: string | null;
}

const FIELD_ALIASES: Record<keyof Matter["fields"], string[]> = {
  clientNames: ["client", "client name", "client names", "buyer", "seller"],
  propertyAddress: ["property address", "property", "address", "premises"],
  block: ["block"],
  lot: ["lot"],
  purchasePrice: ["purchase price", "price", "sale price"],
  deposit: ["deposit", "initial deposit", "contract deposit"],
  closingDate: ["closing date", "closing", "estimated closing"],
  opposingCounsel: ["opposing counsel", "opposing attorney", "adversary counsel"],
  titleCompany: ["title company", "title", "title agency"],
  municipality: ["municipality", "town", "city"],
  county: ["county"],
  lender: ["lender", "mortgage lender"],
  realtors: ["realtor", "realtors", "agent"],
};

export function practicePantherDeepLink(id: string): string {
  return `https://app.practicepanther.com/Project/Details/${encodeURIComponent(id)}`;
}

export function customFieldValue(fields: PpCustomField[] | null | undefined, aliases: string[]): string {
  if (!fields?.length) return "";
  const hit = fields.find((field) => {
    const label = field.custom_field_ref?.label?.toLowerCase().trim() ?? "";
    return aliases.some((alias) => label === alias || label.includes(alias));
  });
  if (!hit) return "";
  if (hit.value_string) return hit.value_string;
  if (hit.value_number != null) return formatMaybeMoney(hit.value_number, hit.custom_field_ref?.label ?? "");
  if (hit.value_date_time) return formatDate(hit.value_date_time);
  if (hit.value_boolean != null) return hit.value_boolean ? "Yes" : "No";
  return "";
}

export function roleFromRelationship(name: string): ContactRole {
  const n = name.toLowerCase();
  if (/oppos|advers|buyer.?att|seller.?att|counsel/.test(n)) return "opposing";
  if (/realt|broker|agent/.test(n)) return "realtor";
  if (/title/.test(n)) return "title";
  if (/lend|mortgage|bank/.test(n)) return "lender";
  if (/client|buyer|seller|executor|tenant|landlord/.test(n)) return "client";
  return "other";
}

export function mapPracticePantherMatter(input: {
  matter: PpMatter;
  relationships?: PpRelationship[];
  contacts?: PpContact[];
  events?: PpEvent[];
}): Matter {
  const { matter } = input;
  const number = String(matter.number ?? "").trim() || matter.id.slice(0, 8);
  const title = matter.display_name || matter.name || `Matter ${number}`;
  const fields = matter.custom_field_values ?? [];
  const contactsById = new Map((input.contacts ?? []).map((c) => [c.id, c]));
  const contacts: Contact[] = [];

  if (matter.account_ref?.display_name) {
    contacts.push({
      role: "client",
      name: matter.account_ref.display_name,
      email: "",
    });
  }

  for (const rel of input.relationships ?? []) {
    const contact = rel.contact_ref?.id ? contactsById.get(rel.contact_ref.id) : undefined;
    const name = contact?.display_name || rel.contact_ref?.display_name || rel.name || "Contact";
    contacts.push({
      role: roleFromRelationship(rel.name || ""),
      name,
      email: contact?.email || "",
      phone: contact?.phone_mobile || contact?.phone_work || contact?.phone_home || undefined,
      org: rel.contact_ref?.account_ref?.display_name || undefined,
    });
  }

  const mappedFields = {
    clientNames: customFieldValue(fields, FIELD_ALIASES.clientNames) || matter.account_ref?.display_name || "",
    propertyAddress: customFieldValue(fields, FIELD_ALIASES.propertyAddress),
    block: customFieldValue(fields, FIELD_ALIASES.block),
    lot: customFieldValue(fields, FIELD_ALIASES.lot),
    purchasePrice: customFieldValue(fields, FIELD_ALIASES.purchasePrice),
    deposit: customFieldValue(fields, FIELD_ALIASES.deposit),
    closingDate: customFieldValue(fields, FIELD_ALIASES.closingDate),
    opposingCounsel: customFieldValue(fields, FIELD_ALIASES.opposingCounsel),
    titleCompany: customFieldValue(fields, FIELD_ALIASES.titleCompany),
    municipality: customFieldValue(fields, FIELD_ALIASES.municipality),
    county: customFieldValue(fields, FIELD_ALIASES.county),
    lender: customFieldValue(fields, ["lender", "mortgage lender"]),
    realtors: customFieldValue(fields, ["realtor", "realtors", "agent"]),
  };

  const events: MatterEvent[] = (input.events ?? []).map((event) => ({
    id: event.id,
    subject: event.subject || "Calendar event",
    start: event.start_date_time ? formatDateTime(event.start_date_time) : "",
    location: event.location || undefined,
  }));

  const practice = inferPractice(title, mappedFields.propertyAddress);
  return {
    number,
    title,
    practice,
    side: practice === "estate" ? "estate" : practice === "lease" ? "landlord" : "buyer",
    status: matter.status || "Open",
    site: practice === "estate" ? "EstateProbate" : practice === "lease" ? "Lease" : "RealEstateFiles",
    folderName: `${number} - ${title}`,
    sharePointUrl: sharePointFor(practice, number, title),
    practicePantherUrl: practicePantherDeepLink(matter.id),
    practicePantherId: matter.id,
    dates: {
      estimatedClosing: mappedFields.closingDate || undefined,
      deposit: customFieldValue(fields, ["deposit date"]) || undefined,
      inspections: customFieldValue(fields, ["inspection"]) || undefined,
      mortgageCommitment: customFieldValue(fields, ["mortgage commitment", "commitment"]) || undefined,
      arConcluded: customFieldValue(fields, ["attorney review", "ar concluded"]) || undefined,
    },
    contacts: dedupeContacts(contacts),
    fields: mappedFields,
    events,
    existingFiles: { "C&R": [], Title: [], Inspections: [], Agreement: [], Closing: [], "2. Drafts": [] },
    source: "practicepanther",
  };
}

function inferPractice(title: string, address: string): PracticeArea {
  const hay = `${title} ${address}`.toLowerCase();
  if (/estate|probate|will|trust/.test(hay)) return "estate";
  if (/lease|tenant|landlord/.test(hay)) return "lease";
  return "real-estate";
}

function sharePointFor(practice: PracticeArea, number: string, title: string): string {
  const site = practice === "estate" ? "EstateProbate" : practice === "lease" ? "Lease" : "RealEstateFiles";
  return `https://kapadialaw.sharepoint.com/sites/${site}/Shared%20Documents/${encodeURIComponent(`${number} - ${title}`)}`;
}

function dedupeContacts(contacts: Contact[]): Contact[] {
  const seen = new Set<string>();
  return contacts.filter((c) => {
    const key = `${c.role}:${c.name}:${c.email}`.toLowerCase();
    if (seen.has(key)) return false;
    seen.add(key);
    return true;
  });
}

function formatMaybeMoney(value: number, label: string): string {
  if (/price|deposit|amount|credit/.test(label.toLowerCase())) {
    return value.toLocaleString("en-US", { style: "currency", currency: "USD" });
  }
  return String(value);
}

function formatDate(value: string): string {
  const d = new Date(value);
  if (Number.isNaN(d.getTime())) return value;
  return d.toLocaleDateString("en-US", { month: "long", day: "numeric", year: "numeric" });
}

function formatDateTime(value: string): string {
  const d = new Date(value);
  if (Number.isNaN(d.getTime())) return value;
  return d.toLocaleString("en-US", { month: "long", day: "numeric", year: "numeric", hour: "numeric", minute: "2-digit" });
}
