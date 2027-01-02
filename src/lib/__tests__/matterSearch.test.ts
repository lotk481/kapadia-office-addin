import { describe, expect, it } from "vitest";
import { detectEmailMatter, searchMatters } from "../matterSearch";
import type { Matter } from "../types";

function matter(number: string, client: string, address: string, email: string, opposing: string): Matter {
  return {
    number,
    title: `${number} - ${client}`,
    practice: "real-estate",
    side: "buyer",
    status: "Open",
    site: "RealEstateFiles",
    folderName: `${number} - ${client}`,
    sharePointUrl: "",
    practicePantherUrl: "",
    practicePantherId: "",
    dates: {},
    contacts: [{ role: "client", name: client, email }],
    fields: {
      clientNames: client,
      propertyAddress: address,
      block: "N/A",
      lot: "N/A",
      purchasePrice: "N/A",
      deposit: "N/A",
      closingDate: "N/A",
      opposingCounsel: opposing,
      titleCompany: "N/A",
      municipality: "N/A",
      county: "N/A",
    },
    events: [],
    existingFiles: {},
    source: "sharepoint",
  };
}

const matters = [
  matter("4811", "Sneha Patil", "10 Patil Road, Ridgewood, NJ", "sneha.patil@example.com", "Golub Counsel"),
  matter("4746", "Vicente Paragas", "12 Seller Road, Paramus, NJ", "vicente.paragas@example.com", "Ahmed Counsel"),
];

describe("matter search and email detection", () => {
  it("searches by number, client, address, and opposing party", () => {
    expect(searchMatters("4746", matters).map((item) => item.number)).toEqual(["4746"]);
    expect(searchMatters("Paragas", matters).map((item) => item.number)).toEqual(["4746"]);
    expect(searchMatters("Seller Road", matters).map((item) => item.number)).toEqual(["4746"]);
    expect(searchMatters("Ahmed Counsel", matters).map((item) => item.number)).toEqual(["4746"]);
  });

  it("detects the open email and does not fall back to an unrelated matter", () => {
    const hit = detectEmailMatter(
      {
        from: "vicente.paragas@example.com",
        to: ["tejas@kapadialaw.com"],
        cc: [],
        subject: "Seller docs",
        bodyText: "Please review the deed.",
      },
      matters,
    );
    expect(hit?.matter.number).toBe("4746");
    expect(hit?.reason).toMatch(/contact/);

    const miss = detectEmailMatter(
      {
        from: "other@example.com",
        to: ["tejas@kapadialaw.com"],
        cc: [],
        subject: "Unrelated question",
        bodyText: "Can we talk tomorrow?",
      },
      matters,
    );
    expect(miss).toBeNull();
  });

  it("ignores firm addresses and no-reply senders when matching contacts", () => {
    const withFirmContact = [
      {
        ...matters[1],
        contacts: [
          { role: "client" as const, name: "Vicente Paragas", email: "vicente.paragas@example.com" },
          { role: "other" as const, name: "Tejas", email: "tejas@kapadialaw.com" },
        ],
      },
    ];
    const receipt = detectEmailMatter(
      {
        from: "noreply@parkmobile.io",
        to: ["tejas@kapadialaw.com"],
        cc: [],
        subject: "ParkMobile receipt",
        bodyText: "Thanks for parking.",
      },
      withFirmContact,
      "tejas@kapadialaw.com",
    );
    expect(receipt).toBeNull();
    const digest = detectEmailMatter(
      {
        from: "Quora Digest <no-reply@quora.com>",
        to: ["support@kapadialaw.com"],
        cc: [],
        subject: "Quora Digest",
        bodyText: "Top stories",
      },
      withFirmContact,
    );
    expect(digest).toBeNull();
  });
});
