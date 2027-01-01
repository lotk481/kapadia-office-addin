import { describe, expect, it } from "vitest";
import { listRowToMatter, parseMatterNumber } from "../milestones";
import { buildUnsentDraftPayload } from "../draftMail";
import { outlookManifest, wordManifest } from "../manifests";
import { scanCompose } from "../guardrails";
import { isConsumerAccount } from "../firmConfig";
import { WORD_TEMPLATES_ENABLED } from "../featureFlags";
import { buildTemplate } from "../templates";
import { SAMPLE_MATTERS } from "../sampleData";
import { defaultDraftRecipients, draftSubject, matterDraftContacts } from "../draftRecipients";

describe("Case Milestones mapping", () => {
  it("reads a matter number from a Case Milestones title", () => {
    expect(parseMatterNumber("4811 - Rivera, 18 Willow Bend")).toBe("4811");
    expect(parseMatterNumber("2026 year only")).toBeNull();
  });

  it("maps SharePoint list fields onto a live matter", () => {
    const matter = listRowToMatter(
      {
        Title: "4811 - Rivera",
        ClientName: "Alex Rivera",
        ClientEmail: "alex.rivera@example.com",
        PropertyAddress: "18 Willow Bend, Ridgewood, NJ",
        Date_x002d_Closing: "2027-02-06",
      },
      "RealEstateFiles",
      "milestones",
    );
    expect(matter?.number).toBe("4811");
    expect(matter?.source).toBe("sharepoint");
    expect(matter?.site).toBe("RealEstateFiles");
    expect(matter?.fields.clientNames).toBe("Alex Rivera");
  });

  it("reads every email stored on the SharePoint matter row", () => {
    const matter = listRowToMatter(
      {
        Title: "4811 - Rivera",
        ClientName: "Alex Rivera",
        ClientEmail: "alex.rivera@example.com",
        ClientEmail2: "jordan.rivera@example.com",
        OpposingAttorneyEmail: "tbrennan@example.com",
        TitleEmail: "closings@example.com",
        LenderEmail: "morgan.ellis@example.com",
      },
      "RealEstateFiles",
      "milestones",
    );
    expect(matter?.contacts.map((contact) => contact.email)).toEqual([
      "alex.rivera@example.com",
      "jordan.rivera@example.com",
      "tbrennan@example.com",
      "closings@example.com",
      "morgan.ellis@example.com",
    ]);
  });
});

describe("Word draft recipients", () => {
  it("fills To from client emails and CC from support plus other matter contacts", () => {
    const contacts = matterDraftContacts(SAMPLE_MATTERS[0], []);
    const defaults = defaultDraftRecipients(contacts);
    expect(defaults.to).toEqual(["alex.rivera@example.com", "jordan.rivera@example.com"]);
    expect(defaults.cc[0]).toBe("support@kapadialaw.com");
    expect(defaults.cc).toContain("tbrennan@example.com");
    expect(defaults.cc).not.toContain("associate@kapadialaw.com");
    expect(draftSubject(SAMPLE_MATTERS[0], "Buyer-Rider.docx")).toContain("4811");
  });

  it("leaves To empty when the matter has no contact email", () => {
    const bare = { ...SAMPLE_MATTERS[0], contacts: [{ role: "client" as const, name: "Alex Rivera", email: "" }] };
    const defaults = defaultDraftRecipients(matterDraftContacts(bare, []));
    expect(defaults.to).toEqual([]);
    expect(defaults.cc).toEqual(["support@kapadialaw.com"]);
  });
});

describe("unsent drafts", () => {
  it("builds a draft payload and never includes a send action", () => {
    const payload = buildUnsentDraftPayload({
      fromMailbox: "tejas@kapadialaw.com",
      to: ["alex.rivera@example.com"],
      cc: [],
      subject: "4811 rider",
      html: "<p>Please review the rider.</p>",
      attachments: [{ name: "Buyer-Rider.docx", contentType: "application/vnd.openxmlformats-officedocument.wordprocessingml.document", contentBytes: "QQ==" }],
    });
    expect(payload.subject).toBe("4811 rider");
    expect(JSON.stringify(payload)).not.toMatch(/send/i);
    expect(payload.attachments).toHaveLength(1);
    expect(JSON.stringify(payload)).not.toMatch(/\/send/);
  });

  it("keeps SharePoint files on an unsent draft payload", () => {
    const payload = buildUnsentDraftPayload({
      fromMailbox: "tejas@kapadialaw.com",
      to: ["alex.rivera@example.com"],
      cc: [],
      subject: "4811 rider",
      html: "<p>Please review the attached files.</p>",
      attachments: [
        { name: "Buyer-Rider.docx", contentType: "application/vnd.openxmlformats-officedocument.wordprocessingml.document", contentBytes: "QQ==" },
        { name: "Survey.pdf", contentType: "application/pdf", contentBytes: "Qg==" },
      ],
    });
    expect(payload.attachments.map((file) => file.name)).toEqual(["Buyer-Rider.docx", "Survey.pdf"]);
    expect(payload.attachments.every((file) => file["@odata.type"] === "#microsoft.graph.fileAttachment")).toBe(true);
  });

  it("refuses associate@, consumer accounts, and wire details", () => {
    expect(() =>
      buildUnsentDraftPayload({
        fromMailbox: "tejas@kapadialaw.com",
        to: ["alex.rivera@example.com"],
        cc: ["associate@kapadialaw.com"],
        subject: "Hello",
        html: "<p>Hi</p>",
        attachments: [],
      }),
    ).toThrow(/associate@/);
    expect(() =>
      buildUnsentDraftPayload({
        fromMailbox: "someone@outlook.com",
        to: ["alex.rivera@example.com"],
        cc: [],
        subject: "Hello",
        html: "<p>Hi</p>",
        attachments: [],
      }),
    ).toThrow(/Outlook.com/);
    expect(() =>
      buildUnsentDraftPayload({
        fromMailbox: "tejas@kapadialaw.com",
        to: ["alex.rivera@example.com"],
        cc: [],
        subject: "Wire",
        html: "<p>Routing number: 021000021</p>",
        attachments: [],
      }),
    ).toThrow(/Wire/);
    expect(isConsumerAccount("user@hotmail.com")).toBe(true);
  });
});

describe("document guardrails", () => {
  it("blocks wire details and associate CC", () => {
    const findings = scanCompose({
      subject: "Closing",
      bodyText: "Account number: 123456789",
      bodyHtml: "<p>Account number: 123456789</p>",
      to: ["client@example.com"],
      cc: ["associate@kapadialaw.com"],
      attachments: [],
    });
    expect(findings.map((f) => f.id)).toEqual(expect.arrayContaining(["wire-details", "cc-associate"]));
    expect(findings.find((f) => f.id === "cc-associate")?.severity).toBe("block");
  });
});

describe("Word templates", () => {
  it("keeps the Word template tool off while leaving template generation available", () => {
    expect(WORD_TEMPLATES_ENABLED).toBe(false);
    const built = buildTemplate("buyer-ar-explanation", SAMPLE_MATTERS[0], "tejas");
    expect(built.html).toContain("Times New Roman");
  });
});

describe("manifests", () => {
  it("exposes Outlook tools on the Word and Outlook ribbons and supports pinning", () => {
    const outlook = outlookManifest("https://example.test");
    const word = wordManifest("https://example.test");
    expect(outlook).toContain("SupportsPinning>true");
    expect(outlook).toContain("Kapadia Law");
    expect(outlook).not.toContain("OpenMatterRead");
    expect(word).not.toContain("OpenWordMatter");
    expect(outlook).toContain("login.microsoftonline.com");
    expect(word).not.toContain("OpenWordTemplate");
    expect(outlook).toContain("OpenKapadiaRead");
    expect(word).toContain("OpenWordPane");
    expect(word).toContain("graph.microsoft.com");
  });

  it("escapes task pane query strings and uses version 1.3.2.0", () => {
    const outlook = outlookManifest("https://lotk481.github.io/kapadia-office-addin");
    const word = wordManifest("https://lotk481.github.io/kapadia-office-addin");
    for (const manifest of [outlook, word]) {
      expect(manifest).toContain("<Version>1.3.2.0</Version>");
      expect(manifest).toContain("?v=1.3.2&amp;tool=matter");
      expect(manifest).not.toMatch(/\?v=1\.3\.2&tool=/);
      expect(manifest).not.toMatch(/&(?!amp;|lt;|gt;|quot;|apos;)/);
    }
  });
});
