import { extractMatterNumbers } from "./matterDetect";
import type { Matter } from "./types";

export type MatterMatch = {
  matter: Matter;
  reason: string;
};

export type EmailMatterInput = {
  from: string;
  to: string[];
  cc: string[];
  subject: string;
  bodyText: string;
};

const RECENT_KEY = "kapadia.recentMatters";

function haystack(matter: Matter): string {
  return [
    matter.number,
    matter.title,
    matter.folderName,
    matter.fields.clientNames,
    matter.fields.propertyAddress,
    matter.fields.opposingCounsel,
    matter.fields.titleCompany,
    ...matter.contacts.map((contact) => `${contact.name} ${contact.email}`),
  ]
    .join(" ")
    .toLowerCase();
}

export function searchMatters(query: string, matters: Matter[]): Matter[] {
  const needle = query.trim().toLowerCase();
  if (!needle) return [];
  return matters.filter((matter) => haystack(matter).includes(needle)).slice(0, 12);
}

function addressOf(value: string): string {
  const angled = value.match(/<([^>]+)>/);
  return (angled ? angled[1] : value).trim().toLowerCase();
}

export function isIgnoredContact(address: string, mailboxUser = ""): boolean {
  const email = addressOf(address);
  if (!email) return true;
  if (email.endsWith("@kapadialaw.com")) return true;
  if (mailboxUser && email === addressOf(mailboxUser)) return true;
  const local = email.split("@")[0] || "";
  return /^(no-?reply|donotreply|do-not-reply|notifications?|mailer-daemon)$/i.test(local);
}

function emailsOf(input: EmailMatterInput, mailboxUser = ""): string[] {
  return [input.from, ...input.to, ...input.cc]
    .map(addressOf)
    .filter((value) => value && !isIgnoredContact(value, mailboxUser));
}

export function detectEmailMatter(input: EmailMatterInput, matters: Matter[], mailboxUser = ""): MatterMatch | null {
  const text = `${input.subject}\n${input.bodyText}`;
  for (const number of extractMatterNumbers(text)) {
    const matter = matters.find((item) => item.number === number);
    if (matter) return { matter, reason: `Matter number ${number} is in the email.` };
  }

  const addresses = emailsOf(input, mailboxUser);
  const byEmail = matters.find((matter) =>
    matter.contacts.some((contact) => {
      const email = addressOf(contact.email || "");
      return Boolean(email) && !isIgnoredContact(email, mailboxUser) && addresses.includes(email);
    }),
  );
  if (byEmail) return { matter: byEmail, reason: `A sender or recipient matches a contact on matter ${byEmail.number}.` };

  const lower = text.toLowerCase();
  const byAddress = matters.find((matter) => {
    const street = matter.fields.propertyAddress.split(",")[0]?.trim().toLowerCase();
    return Boolean(street && street !== "n/a" && street.length > 5 && lower.includes(street));
  });
  if (byAddress) return { matter: byAddress, reason: `The property address matches matter ${byAddress.number}.` };

  const byClient = matters.find((matter) => {
    const name = matter.fields.clientNames.trim().toLowerCase();
    return name.length > 4 && name !== "n/a" && lower.includes(name);
  });
  if (byClient) return { matter: byClient, reason: `The client name matches matter ${byClient.number}.` };

  const byOpposing = matters.find((matter) => {
    const name = matter.fields.opposingCounsel.trim().toLowerCase();
    return name.length > 4 && name !== "n/a" && lower.includes(name);
  });
  if (byOpposing) return { matter: byOpposing, reason: `The opposing party matches matter ${byOpposing.number}.` };

  return null;
}

export function readRecentMatters(): string[] {
  if (typeof localStorage === "undefined") return [];
  try {
    const parsed = JSON.parse(localStorage.getItem(RECENT_KEY) || "[]") as unknown;
    return Array.isArray(parsed) ? parsed.filter((item) => typeof item === "string").slice(0, 8) : [];
  } catch {
    return [];
  }
}

export function rememberRecentMatter(number: string): string[] {
  const next = [number, ...readRecentMatters().filter((item) => item !== number)].slice(0, 8);
  if (typeof localStorage !== "undefined") localStorage.setItem(RECENT_KEY, JSON.stringify(next));
  return next;
}

export function manualMatterForEmail(emailKey: string): string | null {
  if (typeof localStorage === "undefined" || !emailKey) return null;
  try {
    const parsed = JSON.parse(localStorage.getItem("kapadia.manualMatter") || "null") as { key?: string; number?: string } | null;
    return parsed?.key === emailKey && parsed.number ? parsed.number : null;
  } catch {
    return null;
  }
}

export function clearedMatterStaysCleared(clearedKey: string, emailKey: string): boolean {
  return Boolean(clearedKey) && clearedKey === emailKey;
}

export function saveManualMatter(emailKey: string, number: string | null): void {
  if (typeof localStorage === "undefined") return;
  if (!emailKey || !number) {
    localStorage.removeItem("kapadia.manualMatter");
    return;
  }
  localStorage.setItem("kapadia.manualMatter", JSON.stringify({ key: emailKey, number }));
}
