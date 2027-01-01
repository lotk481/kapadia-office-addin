import { describe, expect, it } from "vitest";
import { detectMatter, extractMatterNumbers } from "../matterDetect";
import { scanCompose } from "../guardrails";
import { findDuplicateNames, oversizedPdfs, suggestFolder } from "../filing";
import { fillPlaceholders, remainingBlanks, stripHighlights } from "../placeholders";
import { compareRiders, comparisonTableHtml } from "../redline";
import { buildTemplate } from "../templates";
import { SAMPLE_MATTERS, SAMPLE_OPPOSING_REDLINE, SAMPLE_OUR_RIDER } from "../sampleData";
import { outlookManifest, wordManifest } from "../manifests";

describe("matter detection", () => {
  it("finds a 4-digit matter number and ignores years", () => {
    expect(extractMatterNumbers("Re: 4811 closing in 2026")).toEqual(["4811"]);
    expect(detectMatter("Inspection for 18 Willow Bend, Ridgewood")?.number).toBe("4811");
    expect(detectMatter("4790 seller rider")?.number).toBe("4790");
  });
});

describe("guardrails", () => {
  it("flags placeholders, missing attachments, size, and associate CC", () => {
    const findings = scanCompose({
      subject: "4811 [INSERT]",
      bodyText: "Please find attached the summary. Deposit TBD.",
      bodyHtml: '<p>Deposit <span style="background:yellow">TBD</span></p>',
      to: ["alex.rivera@example.com"],
      cc: ["associate@kapadialaw.com"],
      attachments: [],
    });
    const ids = findings.map((f) => f.id);
    expect(ids).toEqual(expect.arrayContaining(["yellow", "placeholder", "missing-attach", "cc-associate"]));
    expect(findings.find((f) => f.id === "cc-associate")?.severity).toBe("block");
  });

  it("flags attachments over 25 MB", () => {
    const findings = scanCompose({
      subject: "Report",
      bodyText: "See attached.",
      bodyHtml: "<p>See attached.</p>",
      to: ["a@example.com"],
      cc: [],
      attachments: [{ name: "big.pdf", sizeBytes: 26 * 1024 * 1024 }],
    });
    expect(findings.some((f) => f.id === "size")).toBe(true);
  });
});

describe("filing", () => {
  it("suggests Inspections and catches duplicates and oversized PDFs", () => {
    expect(suggestFolder("Inspection Report", "", ["Inspection-Report.pdf"])).toBe("Inspections");
    expect(findDuplicateNames(["Inspection-Report.pdf"], ["Inspection-Report.pdf"])).toEqual(["Inspection-Report.pdf"]);
    expect(oversizedPdfs([{ name: "Inspection-Photos.pdf", sizeBytes: 28_400_000 }])).toHaveLength(1);
  });
});

describe("placeholders and templates", () => {
  it("fills matter fields and highlights leftovers", () => {
    const matter = SAMPLE_MATTERS[0];
    const result = fillPlaceholders("Buyer [CLIENT NAME] at [PROPERTY ADDRESS]. Extra [INSERT NAME].", matter);
    expect(result.html).toContain("Alex Rivera and Jordan Rivera");
    expect(result.html).toContain("18 Willow Bend");
    expect(remainingBlanks(result.html).length).toBeGreaterThan(0);
    expect(stripHighlights('<span style="background:yellow">TBD</span>')).toBe("TBD");
  });

  it("builds Times New Roman 11pt templates with the mailbox signature", () => {
    const built = buildTemplate("buyer-next-steps", SAMPLE_MATTERS[0], "attorney");
    expect(built.html).toContain("Times New Roman");
    expect(built.html).toContain("11pt");
    expect(built.html).toContain("Michelle Ali, Esq.");
    expect(built.subject).toContain("4811");
    const poisoned = {
      ...SAMPLE_MATTERS[0],
      fields: { ...SAMPLE_MATTERS[0].fields, clientNames: `<img src=x onerror=alert(1)>` },
    };
    const unsafe = buildTemplate("buyer-ar-explanation", poisoned, "tejas");
    expect(unsafe.html).not.toContain("<img");
    expect(unsafe.html).toContain("&lt;img");
  });
});

describe("redline table", () => {
  it("builds a 4-column comparison", () => {
    const rows = compareRiders(SAMPLE_OUR_RIDER, SAMPLE_OPPOSING_REDLINE);
    expect(rows.some((r) => r.status === "Modified")).toBe(true);
    expect(rows.some((r) => r.status === "No response")).toBe(true);
    expect(rows.some((r) => r.status === "New from opposing")).toBe(true);
    const html = comparisonTableHtml(rows);
    expect(html).toContain("Item/Section");
    expect(html).toContain("Our Rider");
    expect(html).toContain("Opposing Response");
    expect(html).toContain("Status/Notes");
    expect(html).toContain("Times New Roman");
  });
});

describe("manifests", () => {
  it("wires the live host into both manifests", () => {
    const outlook = outlookManifest("https://example.test");
    const word = wordManifest("https://example.test");
    expect(outlook).toContain("https://example.test/");
    expect(outlook).toContain("Mailbox");
    expect(word).toContain("Document");
    expect(word).toContain("ReadWriteDocument");
  });
});
