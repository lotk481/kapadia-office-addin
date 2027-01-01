import { decodePath } from "./folderLink";
import type { Matter } from "./types";

const YEAR = /^(19|20)\d{2}$/;

/** 4-digit matter number at the start of a folder name, such as "4746 - Paragas". */
export function matterNumberFromPath(pathOrUrl: string): string | null {
  const decoded = decodePath(pathOrUrl || "");
  const clean = decoded.split("?")[0].replace(/\\/g, "/");
  const parts = clean.split("/").filter(Boolean);
  for (const part of parts) {
    const lead = part.match(/^(\d{4})\b/);
    if (lead && !YEAR.test(lead[1])) return lead[1];
  }
  return null;
}

export function matterForFolder(
  pathOrUrl: string,
  matters: Matter[],
): { number: string | null; matter: Matter | null; note: string } {
  const number = matterNumberFromPath(pathOrUrl);
  if (!number) {
    return {
      number: null,
      matter: null,
      note: "The chosen folder has no 4-digit matter number. No matter facts were used.",
    };
  }
  const matter = matters.find((item) => item.number === number) ?? null;
  if (!matter) {
    return {
      number,
      matter: null,
      note: `Matter ${number} was read from the folder path, but Case Milestones has no matching live record. No matter facts were used.`,
    };
  }
  return {
    number,
    matter,
    note: `Matter ${number} was matched from the folder path to Case Milestones.`,
  };
}

/** Refuse facts whose matter number is not the chosen folder's matter number. */
export function assertMatterMatchesFolder(folderNumber: string | null, matter: Matter | null): void {
  if (!matter) return;
  if (!folderNumber) {
    throw new Error("Refusing to insert matter facts because the chosen folder has no matter number.");
  }
  if (matter.number !== folderNumber) {
    throw new Error(
      `Refusing to insert facts from matter ${matter.number} because the chosen folder is matter ${folderNumber}.`,
    );
  }
}

export function liveSharePointMatters(matters: Matter[]): Matter[] {
  return matters.filter((matter) => matter.source === "sharepoint");
}
