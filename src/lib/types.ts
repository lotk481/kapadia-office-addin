export type PracticeArea = "real-estate" | "lease" | "estate" | "litigation";

export type MailboxId = "tejas" | "support" | "attorney";

export type ContactRole =
  | "client"
  | "realtor"
  | "title"
  | "lender"
  | "opposing"
  | "other";

export interface Contact {
  role: ContactRole;
  name: string;
  email: string;
  phone?: string;
  org?: string;
}

export interface MatterDates {
  arConcluded?: string;
  deposit?: string;
  inspections?: string;
  mortgageCommitment?: string;
  estimatedClosing?: string;
  signing?: string;
}

export interface MatterFields {
  clientNames: string;
  propertyAddress: string;
  block: string;
  lot: string;
  purchasePrice: string;
  deposit: string;
  closingDate: string;
  opposingCounsel: string;
  titleCompany: string;
  municipality: string;
  county: string;
  lender?: string;
  realtors?: string;
}

export interface Matter {
  number: string;
  title: string;
  practice: PracticeArea;
  side: "buyer" | "seller" | "landlord" | "tenant" | "estate" | "planning";
  status: string;
  site: "RealEstateFiles" | "Lease" | "EstateProbate" | "Litigation";
  folderName: string;
  sharePointUrl: string;
  practicePantherUrl: string;
  practicePantherId: string;
  dates: MatterDates;
  contacts: Contact[];
  fields: MatterFields;
  events: MatterEvent[];
  existingFiles: Record<string, string[]>;
  source: "sample" | "practicepanther" | "sharepoint";
}

export interface MatterEvent {
  id: string;
  subject: string;
  start: string;
  location?: string;
}

export interface SampleAttachment {
  id: string;
  name: string;
  sizeBytes: number;
  contentType: string;
}

export interface SampleEmail {
  id: string;
  folder: "inbox" | "compose";
  from: string;
  to: string[];
  cc: string[];
  subject: string;
  received: string;
  bodyText: string;
  bodyHtml: string;
  attachments: SampleAttachment[];
  graphId?: string;
  mailbox?: string;
  live?: boolean;
}

export interface Clause {
  id: string;
  category: string;
  title: string;
  body: string;
}

export interface GuardrailFinding {
  id: string;
  severity: "block" | "warn";
  title: string;
  detail: string;
}

export interface ComparisonRow {
  item: string;
  ourRider: string;
  opposingResponse: string;
  status: string;
  notes: string;
}

export const SHAREPOINT_FOLDERS = [
  "C&R",
  "Title",
  "Inspections",
  "Agreement",
  "Closing",
  "2. Drafts",
] as const;

export type SharePointFolder = (typeof SHAREPOINT_FOLDERS)[number];

export const MAX_ATTACHMENT_BYTES = 25 * 1024 * 1024;
