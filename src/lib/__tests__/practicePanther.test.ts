import { describe, expect, it } from "vitest";
import { customFieldValue, mapPracticePantherMatter, practicePantherDeepLink, roleFromRelationship } from "../practicePantherMap";
import { SAMPLE_MATTERS } from "../sampleData";

describe("PracticePanther mapping", () => {
  it("builds the Project Details deep link", () => {
    expect(practicePantherDeepLink("abc-123")).toBe("https://app.practicepanther.com/Project/Details/abc-123");
    expect(SAMPLE_MATTERS[0].practicePantherUrl).toContain("/Project/Details/");
  });

  it("maps custom fields, relationships, and events onto a matter", () => {
    const matter = mapPracticePantherMatter({
      matter: {
        id: "2c43afab-666f-4a55-9f92-de987a2ad3db",
        number: 4811,
        display_name: "Rivera purchase",
        status: "Open",
        account_ref: { display_name: "Alex Rivera" },
        custom_field_values: [
          { custom_field_ref: { label: "Property Address" }, value_string: "18 Willow Bend, Ridgewood, NJ 07450" },
          { custom_field_ref: { label: "Purchase Price" }, value_number: 875000 },
          { custom_field_ref: { label: "Block" }, value_string: "4102" },
          { custom_field_ref: { label: "Lot" }, value_string: "17" },
          { custom_field_ref: { label: "Closing Date" }, value_date_time: "2027-02-06T00:00:00+00:00" },
        ],
      },
      relationships: [{ id: "r1", name: "Opposing Counsel", contact_ref: { id: "c1", display_name: "Taylor Brennan" } }],
      contacts: [{ id: "c1", display_name: "Taylor Brennan, Esq.", email: "tbrennan@example.com" }],
      events: [{ id: "e1", subject: "Inspection", start_date_time: "2026-12-22T14:00:00+00:00", location: "Ridgewood" }],
    });
    expect(matter.number).toBe("4811");
    expect(matter.fields.propertyAddress).toContain("Willow Bend");
    expect(matter.fields.purchasePrice).toContain("875,000");
    expect(matter.fields.block).toBe("4102");
    expect(matter.contacts.some((c) => c.role === "opposing" && c.email === "tbrennan@example.com")).toBe(true);
    expect(matter.events[0].subject).toBe("Inspection");
    expect(matter.source).toBe("practicepanther");
  });

  it("classifies relationship roles and reads custom field text", () => {
    expect(roleFromRelationship("Listing Realtor")).toBe("realtor");
    expect(customFieldValue([{ custom_field_ref: { label: "Deposit" }, value_string: "$10,000" }], ["deposit"])).toBe("$10,000");
  });
});
