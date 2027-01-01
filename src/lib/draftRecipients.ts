import { isConsumerAccount } from "./firmConfig";
import type { Contact, Matter, SampleEmail } from "./types";

const EMAIL_RE = /[A-Z0-9._%+-]+@[A-Z0-9.-]+\.[A-Z]{2,}/gi;
const BLOCKED = new Set(["tejas@kapadialaw.com", "associate@kapadialaw.com"]);

export type DraftContact = {
  email: string;
  name: string;
  role: Contact["role"] | "email";
  source: "matter" | "outlook";
};

function usable(email: string): boolean {
  const value = email.trim().toLowerCase();
  if (!/^[a-z0-9._%+-]+@[a-z0-9.-]+\.[a-z]{2,}$/.test(value)) return false;
  if (BLOCKED.has(value)) return false;
  if (isConsumerAccount(value)) return false;
  return true;
}

function add(list: DraftContact[], seen: Set<string>, contact: DraftContact) {
  const email = contact.email.trim().toLowerCase();
  if (!usable(email) || seen.has(email)) return;
  seen.add(email);
  list.push({ ...contact, email });
}

export function matterDraftContacts(matter: Matter, emails: SampleEmail[]): DraftContact[] {
  const found: DraftContact[] = [];
  const seen = new Set<string>();
  for (const contact of matter.contacts) {
    add(found, seen, { email: contact.email, name: contact.name || contact.email, role: contact.role, source: "matter" });
  }
  for (const message of emails) {
    const haystack = `${message.subject}\n${message.bodyText}`;
    if (!haystack.includes(matter.number) && !message.subject.includes(matter.number)) continue;
    for (const address of [message.from, ...message.to, ...message.cc]) {
      for (const match of address.matchAll(EMAIL_RE)) {
        add(found, seen, { email: match[0], name: match[0], role: "email", source: "outlook" });
      }
    }
    for (const match of `${message.bodyText}`.matchAll(EMAIL_RE)) {
      add(found, seen, { email: match[0], name: match[0], role: "email", source: "outlook" });
    }
  }
  return found;
}

export function defaultDraftRecipients(contacts: DraftContact[]): { to: string[]; cc: string[] } {
  const clients = contacts.filter((contact) => contact.role === "client").map((contact) => contact.email);
  const others = contacts.filter((contact) => contact.role !== "client").map((contact) => contact.email);
  const cc = ["support@kapadialaw.com", ...others.filter((email) => !clients.includes(email))];
  return { to: clients, cc: [...new Set(cc)] };
}

export function draftSubject(matter: Matter, documentTitle: string): string {
  const place = matter.fields.propertyAddress && matter.fields.propertyAddress !== "N/A"
    ? matter.fields.propertyAddress
    : matter.title;
  const doc = documentTitle.replace(/\.docx$/i, "").trim();
  return [matter.number, place, doc].filter(Boolean).join(" — ");
}

export function joinAddresses(values: string[]): string {
  return values.join(", ");
}

export function splitAddresses(value: string): string[] {
  return value.split(/[;,]/).map((part) => part.trim()).filter(Boolean);
}

export function toggleAddress(current: string, email: string, present: boolean): string {
  const list = splitAddresses(current).map((item) => item.toLowerCase());
  const next = present ? list.filter((item) => item !== email.toLowerCase()) : [...list, email.toLowerCase()];
  return joinAddresses([...new Set(next)]);
}
