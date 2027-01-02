import { describe, expect, it } from "vitest";
import { crumbPath, isDarkBackground, jumpCrumb, pushCrumb, sideBySideUrl, upCrumb } from "../folderNav";

describe("folder picker and side by side", () => {
  it("moves down and up a folder tree with breadcrumbs", () => {
    const root = [{ id: "root", name: "RealEstateFiles", driveId: "drive" }];
    const down = pushCrumb(root, { id: "matter", name: "4746 - Paragas", driveId: "drive" });
    expect(crumbPath(down)).toBe("RealEstateFiles / 4746 - Paragas");
    expect(upCrumb(down)).toEqual(root);
    expect(upCrumb(root)).toEqual(root);
    const deep = pushCrumb(down, { id: "seller", name: "Seller Docs", driveId: "drive" });
    expect(jumpCrumb(deep, 1)).toEqual(down);
  });

  it("opens Word desktop with an ms-word link and defaults theme to light", () => {
    expect(sideBySideUrl("https://example.test/deed.docx", true)).toBe("ms-word:ofe|u|https://example.test/deed.docx");
    expect(sideBySideUrl("https://example.test/deed.docx", false)).toBe("https://example.test/deed.docx");
    expect(isDarkBackground(undefined)).toBe(false);
    expect(isDarkBackground("#F7F4EC")).toBe(false);
    expect(isDarkBackground("#1F2A44")).toBe(true);
  });
});
