import { describe, expect, it } from "vitest";
import { GRAPH_SIGNED_OUT_NOTICE, graphConnectionNotice } from "../graphNotice";
import { fileNameFromUrl } from "../folderLink";
import { folderUrlForDocument } from "../graphFolder";

describe("Connection page Graph notice", () => {
  it("shows the signed-out sample notice only when no Graph token is present", () => {
    expect(graphConnectionNotice(null, false, false)).toBe(GRAPH_SIGNED_OUT_NOTICE);
    expect(graphConnectionNotice("tejas@kapadialaw.com", true, true)).toBeNull();
    expect(graphConnectionNotice("tejas@kapadialaw.com", true, false)).toBeNull();
  });

  it("reads the open document name instead of the folder name", () => {
    const documentUrl =
      "https://kapadialaw.sharepoint.com/sites/RealEstateFiles/Shared%20Documents/4746%20-%20Paragas/Seller%20Docs/Paragas%20Seller%20Docs.docx";
    expect(fileNameFromUrl(documentUrl)).toBe("Paragas Seller Docs.docx");
    expect(fileNameFromUrl(folderUrlForDocument(documentUrl))).toBe("Seller Docs");
  });
});
