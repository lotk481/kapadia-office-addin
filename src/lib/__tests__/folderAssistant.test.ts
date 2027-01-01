import { describe, expect, it } from "vitest";
import JSZip from "jszip";
import { assistantStamp, encodeShareId, FOLDER_CONFLICT_BEHAVIOR, graphAccessMessage, safeOutputName, sharePointItemPath } from "../folderLink";
import { FOLDER_ASSISTANT_SIGN_IN } from "../../components/FolderAssistantPanel";
import { runFolderAssistant } from "../folderAssistant";
import { assertMatterMatchesFolder, liveSharePointMatters, matterForFolder, matterNumberFromPath } from "../folderMatter";
import { extractDriveFileText, extractPdfText, PDF_SKIP_NOTE } from "../fileText";
import { PDFDocument, StandardFonts } from "pdf-lib";
import { dropPdfTwins, isReadableText } from "../textQuality";
import { extractDocxText } from "../docxText";
import { buildHighlightedDocx, hasIllegalXmlChars, sanitizeXmlText, validateDocx } from "../highlightDocx";
import { SAMPLE_MATTERS } from "../sampleData";
import { DEFAULT_REFERENCE_SOURCES } from "../referenceSources";
import type { Matter } from "../types";

const FOLDER_4746 =
  "https://kapadialaw.sharepoint.com/sites/RealEstateFiles/Shared%20Documents/4746%20-%20Paragas%2C%20Vicente%20V.%20to%20Ahmed%20%26%20Davt/Seller%20Docs";

function liveMatter(number: string, title: string, address: string): Matter {
  return {
    ...SAMPLE_MATTERS[0],
    number,
    title,
    folderName: `${number} - ${title}`,
    source: "sharepoint",
    fields: {
      ...SAMPLE_MATTERS[0].fields,
      clientNames: title,
      propertyAddress: address,
      closingDate: "March 3, 2027",
      opposingCounsel: "Counsel for the other side",
      titleCompany: "Live Title Company",
    },
  };
}

describe("folder assistant", () => {
  it("builds a Graph share id and a new file name without colons", () => {
    expect(encodeShareId("https://kapadialaw.sharepoint.com/sites/RealEstateFiles/Shared Documents/a.docx")).toMatch(/^u!/);
    const name = safeOutputName("Buyer Rider.docx", "2027-01-01T12:00:00");
    expect(name).toBe("Buyer Rider - assistant 2027-01-01T12-00-00.docx");
    expect(name).not.toContain(":");
    const timed = safeOutputName("Deed.docx", assistantStamp(new Date("2027-01-01T22:45:09Z")));
    expect(timed).toMatch(/^Deed - assistant 2027-01-01 \d{6}\.docx$/);
    expect(timed).not.toBe(safeOutputName("Deed.docx", "2027-01-01"));
    expect(FOLDER_CONFLICT_BEHAVIOR).toBe("rename");
    expect(FOLDER_ASSISTANT_SIGN_IN).toBe("Sign in to use the Folder assistant");
  });

  it("fills a template into a new highlighted document and keeps reference sources configurable", async () => {
    const matter = liveMatter("4811", "Alex Rivera", "18 Willow Bend, Ridgewood, NJ 07450");
    const result = await runFolderAssistant({
      instruction: "Fill this template from the matter facts",
      targetName: "Buyer-Rider-template.docx",
      targetText: "Buyer: [CLIENT NAME]\nProperty: [PROPERTY ADDRESS]",
      folderFiles: [{ name: "Fully-Executed-Contract.pdf", text: "Contract for 18 Willow Bend" }],
      matter,
      folderPath: "https://kapadialaw.sharepoint.com/sites/RealEstateFiles/Shared Documents/4811 - Rivera/2. Drafts",
      stamp: "2027-01-01",
    });
    expect(result.outputName).toBe("Buyer-Rider-template - assistant 2027-01-01.docx");
    expect(result.paragraphs.some((paragraph) => paragraph.highlight && paragraph.text.includes("Alex Rivera"))).toBe(true);
    expect(result.bytes.byteLength).toBeGreaterThan(100);
    await validateDocx(result.bytes);
    expect(DEFAULT_REFERENCE_SOURCES.map((source) => source.id)).toContain("case-milestones");
  });

  it("highlights passages that are not in the contract", async () => {
    const result = await runFolderAssistant({
      instruction: "Compare this rider to the contract",
      targetName: "Buyer-Rider.docx",
      targetText: "The buyer may inspect the property. A new rider term applies.",
      folderFiles: [{ name: "Fully-Executed-Contract.pdf", text: "The buyer may inspect the property." }],
      matter: liveMatter("4811", "Alex Rivera", "18 Willow Bend"),
      folderPath: "Shared Documents/4811 - Rivera/2. Drafts",
      stamp: "2027-01-01",
    });
    expect(result.paragraphs.find((paragraph) => paragraph.text.includes("new rider"))?.highlight).toBe(true);
    expect(result.paragraphs.find((paragraph) => paragraph.text.includes("inspect"))?.highlight).toBe(false);
  });

  it("derives matter 4746 from the chosen folder and refuses matter 4811 facts", async () => {
    expect(matterNumberFromPath(FOLDER_4746)).toBe("4746");
    const matters = [
      liveMatter("4811", "Patil, Sneha Rajaram to Golub", "99 Other Street"),
      liveMatter("4746", "Paragas, Vicente V. to Ahmed", "12 Seller Road"),
    ];
    const matched = matterForFolder(FOLDER_4746, matters);
    expect(matched.matter?.number).toBe("4746");
    expect(matched.matter?.fields.propertyAddress).toBe("12 Seller Road");
    expect(() => assertMatterMatchesFolder("4746", matters[0])).toThrow(/Refusing to insert facts from matter 4811/);

    await expect(
      runFolderAssistant({
        instruction: "Write a summary plus a list of blanks and missing facts",
        targetName: "Seller-Docs.docx",
        targetText: "Seller disclosure for the Paragas sale. Purchase price is [PURCHASE PRICE].",
        folderFiles: [],
        matter: matters[0],
        folderPath: FOLDER_4746,
        stamp: "2027-01-01",
      }),
    ).rejects.toThrow(/matter 4811/);

    const safe = await runFolderAssistant({
      instruction: "Write a summary plus a list of blanks and missing facts",
      targetName: "Seller-Docs.docx",
      targetText: "Seller disclosure for the Paragas sale. Purchase price is [PURCHASE PRICE].",
      folderFiles: [],
      matter: matched.matter,
      folderPath: FOLDER_4746,
      stamp: "2027-01-01",
    });
    const text = safe.paragraphs.map((paragraph) => paragraph.text).join("\n");
    expect(text).toContain("12 Seller Road");
    expect(text).not.toContain("99 Other Street");
    expect(text).not.toContain("4811");
  });

  it("uses no matter facts when the folder matter cannot be matched", async () => {
    const result = await runFolderAssistant({
      instruction: "Write a summary plus a list of blanks and missing facts",
      targetName: "Notes.docx",
      targetText: "A short note with a blank: [CLIENT NAME].",
      folderFiles: [],
      matter: null,
      folderPath: "https://kapadialaw.sharepoint.com/sites/RealEstateFiles/Shared Documents/Templates",
      stamp: "2027-01-01",
    });
    const text = result.paragraphs.map((paragraph) => paragraph.text).join("\n");
    expect(text).toMatch(/No matter facts were inserted/);
    expect(text).not.toContain("Alex Rivera");
    expect(text).not.toContain("18 Willow Bend");
  });

  it("keeps sample matters out of a live matter list", () => {
    expect(liveSharePointMatters(SAMPLE_MATTERS)).toEqual([]);
    expect(SAMPLE_MATTERS.some((matter) => matter.source === "sample" && /Sample/.test(matter.title))).toBe(true);
    const live = liveSharePointMatters([SAMPLE_MATTERS[0], liveMatter("4746", "Paragas", "12 Seller Road")]);
    expect(live.map((matter) => matter.number)).toEqual(["4746"]);
    expect(live.every((matter) => matter.source === "sharepoint")).toBe(true);
  });

  it("extracts PDF text and never returns raw PDF bytes", async () => {
    const pdf = await PDFDocument.create();
    const page = pdf.addPage();
    const font = await pdf.embedFont(StandardFonts.TimesRoman);
    page.drawText("Seller disclosure signed by the Paragas seller.", { x: 40, y: 700, size: 12, font });
    const bytes = await pdf.save();
    const extracted = await extractPdfText(bytes.buffer.slice(bytes.byteOffset, bytes.byteOffset + bytes.byteLength) as ArrayBuffer);
    expect(extracted).toContain("Seller disclosure signed");
    expect(extracted).not.toContain("%PDF");

    const binary = new Uint8Array([0x25, 0x50, 0x44, 0x46, 0x00, 0x01, 0x02, 0xff, 0x00, 0x10]);
    const skipped = await extractDriveFileText("scan.pdf", binary.buffer);
    expect(skipped).toBe(PDF_SKIP_NOTE);
    expect(skipped).not.toContain("%PDF");

    const docx = await buildHighlightedDocx([{ text: skipped, highlight: false }]);
    await validateDocx(docx);
    const zip = await JSZip.loadAsync(docx);
    const xml = await zip.file("word/document.xml")?.async("string");
    expect(xml).toContain("PDF text could not be extracted");
    expect(xml).not.toContain("%PDF");
  });

  it("rejects a generated document whose XML is not well-formed", async () => {
    const zip = new JSZip();
    zip.file("[Content_Types].xml", "<Types/>");
    zip.file("_rels/.rels", "<Relationships/>");
    zip.file("word/document.xml", "<w:document><w:t>raw <binary & bytes</w:t></w:document>");
    const bytes = await zip.generateAsync({ type: "uint8array" });
    await expect(validateDocx(bytes)).rejects.toThrow(/not well-formed|missing required/);
  });

  it("writes a summary, blanks, and missing facts from the instruction", async () => {
    const matter = liveMatter("4746", "Paragas, Vicente V.", "12 Seller Road");
    const result = await runFolderAssistant({
      instruction: "Write a summary plus a list of blanks and missing facts",
      targetName: "Seller-Docs.docx",
      targetText: "SELLER DOCS\nThe seller will deliver the deed at closing after the municipal search is complete.\nBuyer name: [CLIENT NAME]\nPrice: ____",
      folderFiles: [{ name: "Contract.pdf", text: "The contract sets the closing for March 3, 2027." }],
      matter,
      folderPath: FOLDER_4746,
      stamp: "2027-01-01",
    });
    const text = result.paragraphs.map((paragraph) => paragraph.text).join("\n");
    expect(text).toContain("Summary of Seller-Docs.docx");
    expect(text).toContain("The seller will deliver the deed at closing");
    expect(text).toContain("Blanks");
    expect(text).toContain("[CLIENT NAME]");
    expect(text).toContain("Missing facts");
    expect(text).toContain("12 Seller Road");
    expect(result.summary).toMatch(/summary, blanks, and missing facts/);
    await validateDocx(result.bytes);
  });

  it("explains a Graph shares 403 without a raw accessDenied failure", () => {
    const message = graphAccessMessage(403, "accessDenied");
    expect(message).toMatch(/403 accessDenied/);
    expect(message).toMatch(/direct SharePoint link/);
    const parsed = sharePointItemPath(FOLDER_4746);
    expect(parsed?.sitePath).toBe("/sites/RealEstateFiles");
    expect(parsed?.libraryRelativePath).toContain("4746 - Paragas");
    expect(parsed?.libraryRelativePath).toContain("Seller Docs");
    expect(matterNumberFromPath("https://kapadialaw.sharepoint.com/sites/RealEstateFiles/Shared%")).toBeNull();
  });

  it("strips every Word control character before writing document.xml", async () => {
    const dirty = "Seller deed\u000Bpackage\u000Cpage\u000Btwo\u0000\uFFFE end";
    expect(sanitizeXmlText(dirty)).toBe("Seller deedpackagepagetwo end");
    expect(sanitizeXmlText(`ok${String.fromCharCode(0xd800)}text`)).toBe("oktext");
    expect(hasIllegalXmlChars(dirty)).toBe(true);

    const source = new JSZip();
    source.file("[Content_Types].xml", "<Types/>");
    source.file(
      "word/document.xml",
      "<w:document><w:body><w:p><w:r><w:t>Seller deed\u000Bpackage and municipal search &#xC; complete for the Paragas closing.</w:t></w:r></w:p><w:p><w:r><w:t>Second\u000Bvertical tab and a form feed\u000Cstay out of the new file.</w:t></w:r></w:p></w:body></w:document>",
    );
    const sourceBytes = await source.generateAsync({ type: "uint8array" });
    const extracted = await extractDocxText(sourceBytes.buffer.slice(sourceBytes.byteOffset, sourceBytes.byteOffset + sourceBytes.byteLength) as ArrayBuffer);
    expect(extracted).toContain("Seller deedpackage");
    expect(hasIllegalXmlChars(extracted)).toBe(false);

    const markdown = await extractDriveFileText("notes.md", new TextEncoder().encode("Markdown note\u000Bwith a vertical tab and form feed\u000C.").buffer);
    expect(hasIllegalXmlChars(markdown)).toBe(false);

    const matter = liveMatter("4746", "Paragas\u000BVicente", "12 Seller\u000CRoad");
    const result = await runFolderAssistant({
      instruction: "Summarize this document and list any blanks or missing facts",
      targetName: "Seller-Docs.docx",
      targetText: extracted,
      folderFiles: [
        { name: "Seller-Docs.pdf", text: "PDF text\u000Bfrom the seller package with enough words to summarize the deed." },
        { name: "notes.md", text: markdown },
      ],
      matter,
      folderPath: FOLDER_4746,
      stamp: "2027-01-01",
    });
    await validateDocx(result.bytes);
    const zip = await JSZip.loadAsync(result.bytes);
    const xml = await zip.file("word/document.xml")?.async("string");
    expect(xml).toBeTruthy();
    expect(hasIllegalXmlChars(xml || "")).toBe(false);
    expect(xml).not.toContain("\u000B");
    expect(xml).not.toContain("\u000C");
    expect(result.paragraphs.map((paragraph) => paragraph.text).join("\n")).toContain("12 SellerRoad");
  });

  it("extracts FlateDecode PDF text with pdf.js and skips a binary PDF", async () => {
    const pdf = await PDFDocument.create();
    const page = pdf.addPage();
    const font = await pdf.embedFont(StandardFonts.TimesRoman);
    page.drawText("Paragas grantor sold the property to Ahmed and Davt for 300000 dollars.", { x: 40, y: 700, size: 12, font });
    const bytes = await pdf.save();
    const extracted = await extractPdfText(bytes.buffer.slice(bytes.byteOffset, bytes.byteOffset + bytes.byteLength) as ArrayBuffer);
    expect(extracted).toContain("Paragas grantor");
    expect(extracted).toContain("Ahmed and Davt");
    expect(extracted).not.toMatch(/[^\x09\x0A\x0D\x20-\x7E]{8,}/);

    const garbage = "º‘z•ky¶é<9Ôó[nà¬€P|8¯·¨’´Eáõcäßñ¥XÍ]".repeat(20);
    expect(isReadableText(garbage)).toBe(false);
  });

  it("prefers a docx over its PDF twin and keeps garbage out of the blanks list", async () => {
    const twins = dropPdfTwins([
      { name: "Seller Docs Review.docx" },
      { name: "Seller Docs Review.pdf" },
      { name: "notes.md" },
    ]);
    expect(twins.kept.map((file) => file.name)).toEqual(["Seller Docs Review.docx", "notes.md"]);
    expect(twins.skipped).toEqual(["Seller Docs Review.pdf"]);

    const garbage = "º‘z•ky¶é<9Ôó[Fóª§ ,¼¹Ù}½‘Ä©ø>@¤¨šdi³IóŠ^HIw?@>o#Ò] ".repeat(30);
    const result = await runFolderAssistant({
      instruction: "Summarize this document and list any blanks or missing facts",
      targetName: "Seller Docs Review.docx",
      targetText: "Vicente Paragas grants the property to Ahmed and Davt. The price is stated in the deed. [HOLD: Instrument No.] ______",
      folderFiles: [
        { name: "Seller Docs Review.pdf", text: garbage },
        { name: "DRAFT FOR REVIEW.pdf", text: garbage },
        { name: "notes.md", text: "Seller Docs Review Notes for the January closing. [Review: marital status]" },
      ],
      matter: liveMatter("4746", "Paragas, Vicente V.", "12 Seller Road"),
      folderPath: FOLDER_4746,
      stamp: "2027-01-01",
    });
    const text = result.paragraphs.map((paragraph) => paragraph.text).join("\n");
    expect(text).toContain("[HOLD: Instrument No.]");
    expect(text).toContain("[Review: marital status]");
    expect(text).not.toContain("Fóª§");
    expect(text).not.toContain("º‘z•ky");
    expect(result.warning).toBe(true);
    expect(result.summary).toMatch(/Skipped Seller Docs Review\.pdf/);
    expect(result.summary).toMatch(/Skipped DRAFT FOR REVIEW\.pdf/);
    expect(result.paragraphs.filter((paragraph) => paragraph.text.startsWith("[")).length).toBeLessThanOrEqual(50);
    await validateDocx(result.bytes);
  });
});
