import { describe, expect, it } from "vitest";
import { clearedMatterStaysCleared } from "../matterSearch";

describe("cleared matter", () => {
  it("keeps the current email cleared until the user restores the detected matter", () => {
    expect(clearedMatterStaysCleared("mail-4791", "mail-4791")).toBe(true);
    expect(clearedMatterStaysCleared("mail-4791", "mail-4713")).toBe(false);
    expect(clearedMatterStaysCleared("", "mail-4791")).toBe(false);
  });
});
