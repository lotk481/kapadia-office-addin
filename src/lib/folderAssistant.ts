import { fillPlaceholders, remainingBlanks } from "./placeholders";
import { safeOutputName } from "./folderLink";
import { assertMatterMatchesFolder, matterNumberFromPath } from "./folderMatter";
import { buildHighlightedDocx, sanitizeXmlText } from "./highlightDocx";
import { dropPdfTwins, isReadableText, isSkipNote, readableBlank } from "./textQuality";
import type { Matter } from "./types";

export type FolderFileText = { name: string; text: string };

export type AssistantResult = {
  summary: string;
  outputName: string;
  paragraphs: { text: string; highlight: boolean }[];
  bytes: Uint8Array;
  warning: boolean;
};

const OUTPUT_CHAR_CAP = 200_000;
const BLANK_CAP = 50;

const FACT_FIELDS: { label: string; value: (matter: Matter) => string }[] = [
  { label: "Client", value: (matter) => matter.fields.clientNames },
  { label: "Property address", value: (matter) => matter.fields.propertyAddress },
  { label: "Purchase price", value: (matter) => matter.fields.purchasePrice },
  { label: "Deposit", value: (matter) => matter.fields.deposit },
  { label: "Closing date", value: (matter) => matter.fields.closingDate },
  { label: "Other attorney", value: (matter) => matter.fields.opposingCounsel },
  { label: "Title company", value: (matter) => matter.fields.titleCompany },
];

function sentences(text: string): string[] {
  return text
    .split(/(?<=[.!?])\s+|\n+/)
    .map((part) => part.trim())
    .filter(Boolean);
}

function usableText(text: string): string {
  return text
    .split("\n")
    .filter((line) => !line.startsWith("[PDF text could not") && !line.startsWith("[This file is not readable"))
    .join("\n")
    .trim();
}

function wants(instruction: string, pattern: RegExp): boolean {
  return pattern.test(instruction);
}

function summaryLines(text: string): string[] {
  const lines = sentences(usableText(text));
  const substantial = lines.filter((line) => line.length >= 40);
  const chosen = (substantial.length ? substantial : [...lines].sort((a, b) => b.length - a.length)).slice(0, 8);
  return chosen.length ? chosen : ["The selected file has no readable text to summarize."];
}

function blanksIn(text: string): string[] {
  if (!isReadableText(text)) return [];
  const found = remainingBlanks(text).filter(readableBlank);
  const underscores = text.match(/_{3,}/g) ?? [];
  const inserts = (text.match(/\b(?:INSERT|BLANK|TBD|TODO)\b[^.\n]{0,40}/gi) ?? []).filter(readableBlank);
  return [...new Set([...found, ...underscores, ...inserts.map((item) => item.trim())])].slice(0, BLANK_CAP);
}

function cleanSources(targetText: string, folderFiles: FolderFileText[]): {
  targetText: string;
  folderFiles: FolderFileText[];
  notes: string[];
} {
  const notes: string[] = [];
  const twins = dropPdfTwins(folderFiles);
  for (const name of twins.skipped) notes.push(`Skipped ${name} because a Word file with the same name was used.`);
  let cleanTarget = targetText;
  if (!isReadableText(targetText) && !isSkipNote(targetText)) {
    cleanTarget = "";
    notes.push("The selected file did not contain readable text and was skipped.");
  } else if (isSkipNote(targetText)) {
    notes.push(targetText);
    cleanTarget = "";
  }
  const folderClean: FolderFileText[] = [];
  for (const file of twins.kept) {
    if (isSkipNote(file.text) || !isReadableText(file.text)) {
      notes.push(`Skipped ${file.name}: PDF text could not be extracted, or the text was not readable.`);
      continue;
    }
    folderClean.push(file);
  }
  return { targetText: cleanTarget, folderFiles: folderClean, notes };
}

function capParagraphs(paragraphs: { text: string; highlight: boolean }[]): {
  paragraphs: { text: string; highlight: boolean }[];
  truncated: boolean;
} {
  const kept: { text: string; highlight: boolean }[] = [];
  let used = 0;
  for (const paragraph of paragraphs) {
    if (used + paragraph.text.length > OUTPUT_CHAR_CAP) {
      kept.push({ text: "The output was truncated at 200 KB of text.", highlight: true });
      return { paragraphs: kept, truncated: true };
    }
    kept.push(paragraph);
    used += paragraph.text.length;
  }
  return { paragraphs: kept, truncated: false };
}

function missingFacts(matter: Matter | null, documentText: string): string[] {
  if (!matter) return [];
  const hay = documentText.toLowerCase();
  return FACT_FIELDS.flatMap((field) => {
    const value = field.value(matter).trim();
    if (!value || value === "N/A") return [`${field.label}: not on the Case Milestones record`];
    if (!hay.includes(value.toLowerCase())) return [`${field.label}: ${value} is on the matter record but not in this file`];
    return [];
  });
}

function matterNote(folderNumber: string | null, matter: Matter | null): string {
  if (matter && folderNumber && matter.number === folderNumber) {
    return `Matter facts are limited to matter ${matter.number}, matched from the chosen folder.`;
  }
  if (folderNumber) {
    return `Matter ${folderNumber} is in the folder path, but no matching Case Milestones record was used. No matter facts were inserted.`;
  }
  return "The chosen folder has no matter number. No matter facts were inserted.";
}

export async function runFolderAssistant(input: {
  instruction: string;
  targetName: string;
  targetText: string;
  folderFiles: FolderFileText[];
  matter: Matter | null;
  folderPath: string;
  stamp: string;
}): Promise<AssistantResult> {
  const folderNumber = matterNumberFromPath(input.folderPath);
  assertMatterMatchesFolder(folderNumber, input.matter);
  const matchedMatter = input.matter && folderNumber && input.matter.number === folderNumber ? input.matter : null;
  input = {
    ...input,
    targetName: sanitizeXmlText(input.targetName),
    targetText: sanitizeXmlText(input.targetText),
    folderFiles: input.folderFiles.map((file) => ({ name: sanitizeXmlText(file.name), text: sanitizeXmlText(file.text) })),
    matter: matchedMatter
      ? {
          ...matchedMatter,
          fields: Object.fromEntries(
            Object.entries(matchedMatter.fields).map(([key, value]) => [key, typeof value === "string" ? sanitizeXmlText(value) : value]),
          ) as Matter["fields"],
        }
      : null,
  };
  const matter = input.matter;
  const cleaned = cleanSources(input.targetText, input.folderFiles);
  input = { ...input, targetText: cleaned.targetText, folderFiles: cleaned.folderFiles };
  const instruction = input.instruction.trim();
  const askFill = wants(instruction, /\b(fill|template|placeholder)\b/i) && !wants(instruction, /\b(summary|summarize|blanks?|missing facts?)\b/i);
  const askCompare = wants(instruction, /\b(compare|comparison|versus|vs\.?)\b/i);
  const askSummary = wants(instruction, /\b(summary|summarize|overview|brief)\b/i) || (!askFill && !askCompare);
  const askBlanks = wants(instruction, /\b(blanks?|placeholders?|unfilled)\b/i);
  const askMissing = wants(instruction, /\bmissing facts?\b/i) || (askBlanks && wants(instruction, /\bmissing\b/i));

  const paragraphs: { text: string; highlight: boolean }[] = [];
  const notes: string[] = [matterNote(folderNumber, matter), ...cleaned.notes];

  if (askFill) {
    if (!matter) {
      paragraphs.push({ text: "No matter facts were inserted.", highlight: true });
      notes.push("The template was not filled because the folder matter could not be matched.");
    } else {
      const filled = fillPlaceholders(input.targetText, matter);
      const lines = filled.html.replace(/<[^>]+>/g, "\n").split(/\n+/).map((line) => line.trim()).filter(Boolean);
      const sourceLines = new Set(input.targetText.split(/\n+/).map((line) => line.trim()));
      paragraphs.push(...lines.map((line) => ({ text: line, highlight: !sourceLines.has(line) })));
      notes.push(
        filled.filled.length
          ? `Filled ${filled.filled.join(", ")} from matter ${matter.number}.`
          : "No known placeholders were found.",
      );
      if (filled.remaining.length) {
        paragraphs.push({ text: "Blanks still open", highlight: true });
        paragraphs.push(...filled.remaining.map((blank) => ({ text: blank, highlight: true })));
      }
    }
  } else if (askCompare) {
    const contract = input.folderFiles.find((file) => /contract|agreement/i.test(file.name)) ?? input.folderFiles[0];
    const contractText = usableText(contract?.text || "");
    paragraphs.push(
      ...sentences(usableText(input.targetText)).map((sentence) => ({
        text: sentence,
        highlight: Boolean(contractText) && !contractText.includes(sentence),
      })),
    );
    notes.push(
      contract
        ? `Compared ${input.targetName} with ${contract.name}.`
        : "No contract file was found in the folder.",
    );
  }

  if (askSummary || askBlanks || askMissing) {
    if (askSummary) {
      paragraphs.push({ text: `Summary of ${input.targetName}`, highlight: false });
      paragraphs.push(...summaryLines(input.targetText).map((line) => ({ text: line, highlight: false })));
      const folderNotes = input.folderFiles
        .map((file) => usableText(file.text))
        .filter(Boolean)
        .slice(0, 3);
      if (folderNotes.length) {
        paragraphs.push({ text: "Other files in the folder", highlight: false });
        paragraphs.push(...folderNotes.map((text) => ({ text: summaryLines(text)[0], highlight: false })));
      }
    }
    if (askBlanks || askMissing || askSummary) {
      const blanks = blanksIn(`${input.targetText}\n${input.folderFiles.map((file) => file.text).join("\n")}`);
      paragraphs.push({ text: "Blanks", highlight: true });
      if (blanks.length) paragraphs.push(...blanks.map((blank) => ({ text: blank, highlight: true })));
      else paragraphs.push({ text: "No blanks or placeholders were found in the selected file or the other folder files.", highlight: false });
    }
    if (askMissing || askSummary) {
      paragraphs.push({ text: "Missing facts", highlight: true });
      const missing = missingFacts(matter, `${input.targetText}\n${input.folderFiles.map((file) => file.text).join("\n")}`);
      if (!matter) {
        paragraphs.push({ text: matterNote(folderNumber, matter), highlight: true });
      } else if (missing.length) {
        paragraphs.push(...missing.map((fact) => ({ text: fact, highlight: true })));
      } else {
        paragraphs.push({ text: `Every listed matter ${matter.number} fact already appears in the file.`, highlight: false });
      }
    }
    notes.push("The instruction asked for a summary, blanks, and missing facts, and the new file follows that request.");
  }

  if (!paragraphs.length) {
    paragraphs.push({ text: `Summary of ${input.targetName}`, highlight: false });
    paragraphs.push(...summaryLines(input.targetText).map((line) => ({ text: line, highlight: false })));
  }

  const capped = capParagraphs(paragraphs);
  if (capped.truncated) notes.push("The output was truncated at 200 KB of text.");
  const outputName = safeOutputName(input.targetName, input.stamp);
  const bytes = await buildHighlightedDocx(capped.paragraphs);
  return {
    summary: notes.join(" "),
    outputName,
    paragraphs: capped.paragraphs,
    bytes,
    warning: cleaned.notes.length > 0 || capped.truncated,
  };
}
