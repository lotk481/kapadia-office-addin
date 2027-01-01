/** Public firm configuration. Client IDs and tenant IDs are not secrets. */

export const FIRM_LEGAL_NAME = "Law Offices of Tejas S. Kapadia, PC";
export const FIRM_SHORT_NAME = "Kapadia Law";
export const FIRM_HOSTNAME = "kapadialaw.sharepoint.com";
export const FIRM_TENANT_ID = "7b34d04d-542a-4091-b880-d17f7750dea9";

/**
 * Existing firm SPA registrations already published in the public add-in repos.
 * Mail uses the Email Search app (Mail.Read / Mail.Read.Shared / Mail.ReadWrite).
 * SharePoint uses the Find & Attach app (Sites.Read.All / Sites.ReadWrite.All).
 * Both registrations use this site root as the SPA redirect URI.
 * No client secret is stored in this static site.
 */
export const MAIL_CLIENT_ID = "599833f7-ddd0-4a23-af13-84acd5679873";
export const SHAREPOINT_CLIENT_ID = "4c433d00-61a0-4368-ae1e-e1c2b50f3cab";

export const FIRM_MAILBOXES = [
  "tejas@kapadialaw.com",
  "support@kapadialaw.com",
  "attorney@kapadialaw.com",
] as const;

export const CONSUMER_MAIL_DOMAINS = ["outlook.com", "hotmail.com", "live.com", "msn.com", "outlook.office.com"];

export const MAIL_SCOPES = [
  "User.Read",
  "Mail.Read",
  "Mail.Read.Shared",
  "Mail.ReadWrite",
];

export const SHAREPOINT_READ_SCOPES = ["User.Read", "Sites.Read.All"];
export const SHAREPOINT_WRITE_SCOPES = ["User.Read", "Sites.ReadWrite.All", "Files.ReadWrite.All"];

export const FIRM_SITES = [
  { key: "realestate", name: "RealEstateFiles", path: "/sites/RealEstateFiles", list: "Case Milestones", kind: "milestones" as const },
  { key: "lease", name: "Lease", path: "/sites/Lease", list: "Lease and Corporate List", kind: "generic" as const },
  { key: "estate", name: "EstateProbate", path: "/sites/EstateProbate", list: "Wills and Trust List", kind: "generic" as const },
  { key: "litigation", name: "Litigation", path: "/sites/Litigation", list: "Litigation Matters", kind: "generic" as const },
] as const;

export type FirmSiteName = (typeof FIRM_SITES)[number]["name"];

export const BASE_PATH = process.env.NEXT_PUBLIC_BASE_PATH ?? "/kapadia-office-addin";

export function isConsumerAccount(email: string): boolean {
  const domain = email.split("@")[1]?.toLowerCase() ?? "";
  return CONSUMER_MAIL_DOMAINS.includes(domain);
}

export function isFirmMailbox(email: string): boolean {
  return FIRM_MAILBOXES.includes(email.trim().toLowerCase() as (typeof FIRM_MAILBOXES)[number]);
}

export function redirectUri(): string {
  if (typeof window === "undefined") {
    return "https://lotk481.github.io/kapadia-office-addin/";
  }
  const origin = window.location.origin.replace(/\/$/, "");
  const path = window.location.pathname.replace(/\/index\.html$/i, "/");
  const base = path.endsWith("/") ? path : `${path}/`;
  return `${origin}${base.startsWith(BASE_PATH) ? BASE_PATH : base}`.replace(/\/?$/, "/");
}
