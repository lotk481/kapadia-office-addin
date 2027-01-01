import { describe, expect, it } from "vitest";
import { sanitizeHtml, textToHtml } from "../sanitizeHtml";

describe("sanitizeHtml", () => {
  it("removes scripts and event handlers from email HTML", () => {
    const clean = sanitizeHtml(`<p>Hello</p><img src=x onerror="alert(1)"><script>alert(1)</script>`);
    expect(clean).toContain("Hello");
    expect(clean.toLowerCase()).not.toContain("script");
    expect(clean.toLowerCase()).not.toContain("onerror");
    expect(clean.toLowerCase()).not.toContain("<img");
  });

  it("escapes Word document text before it becomes HTML", () => {
    const html = textToHtml(`Clause <script>alert(1)</script>\nNext`);
    expect(html).toContain("&lt;script&gt;");
    expect(html).not.toContain("<script>");
  });

  it("keeps yellow highlights and firm formatting", () => {
    const clean = sanitizeHtml(`<p>Deposit <span style="background:yellow">TBD</span></p><div style="font-family:'Times New Roman',Times,serif;font-size:11pt">Letter</div>`);
    expect(clean).toContain("background:yellow");
    expect(clean).toContain("Times New Roman");
  });

  it("drops javascript links", () => {
    const clean = sanitizeHtml(`<a href="javascript:alert(1)">click</a>`);
    expect(clean.toLowerCase()).not.toContain("javascript:");
  });
});
