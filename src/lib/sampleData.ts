import type { Clause, Matter, SampleEmail } from "./types";

const reSite = "https://kapadialaw.sharepoint.com/sites/RealEstateFiles";
const leaseSite = "https://kapadialaw.sharepoint.com/sites/Lease";
const estateSite = "https://kapadialaw.sharepoint.com/sites/EstateProbate";

const PP_IDS: Record<string, string> = {
  "4811": "a1111111-4811-4000-8000-000000004811",
  "4790": "a1111111-4790-4000-8000-000000004790",
  "4822": "a1111111-4822-4000-8000-000000004822",
  "4835": "a1111111-4835-4000-8000-000000004835",
  "4708": "a1111111-4708-4000-8000-000000004708",
};

function pp(n: string) {
  return `https://app.practicepanther.com/Project/Details/${PP_IDS[n]}`;
}

function ppId(n: string) {
  return PP_IDS[n];
}

export const SAMPLE_MATTERS: Matter[] = [
  {
    number: "4811",
    title: "Sample Buyer — 18 Willow Bend, Ridgewood",
    practice: "real-estate",
    side: "buyer",
    status: "Attorney review concluded; inspection period open",
    site: "RealEstateFiles",
    folderName: "4811 - Sample Buyer - 18 Willow Bend, Ridgewood",
    sharePointUrl: `${reSite}/Shared%20Documents/4811%20-%20Sample%20Buyer%20-%2018%20Willow%20Bend%2C%20Ridgewood`,
    practicePantherUrl: pp("4811"),
    practicePantherId: ppId("4811"),
    source: "sample",
    events: [
      { id: "evt-4811-insp", subject: "Home inspection — 18 Willow Bend", start: "December 22, 2026 9:00 AM", location: "18 Willow Bend, Ridgewood, NJ" },
      { id: "evt-4811-close", subject: "Estimated closing", start: "February 6, 2027 10:00 AM", location: "North Jersey Sample Title Agency" },
    ],
    dates: {
      arConcluded: "December 8, 2026",
      deposit: "December 11, 2026",
      inspections: "December 22, 2026",
      mortgageCommitment: "January 16, 2027",
      estimatedClosing: "February 6, 2027",
    },
    contacts: [
      { role: "client", name: "Alex Rivera", email: "alex.rivera@example.com", phone: "(201) 555-0141" },
      { role: "client", name: "Jordan Rivera", email: "jordan.rivera@example.com", phone: "(201) 555-0142" },
      { role: "realtor", name: "Priya Shah", email: "priya.shah@example.com", org: "Sample Ridge Realty", phone: "(201) 555-0190" },
      { role: "title", name: "North Jersey Sample Title", email: "closings@example.com", org: "North Jersey Sample Title Agency" },
      { role: "lender", name: "Morgan Ellis", email: "morgan.ellis@example.com", org: "Sample Community Bank" },
      { role: "opposing", name: "Taylor Brennan, Esq.", email: "tbrennan@example.com", org: "Brennan Sample Law" },
    ],
    fields: {
      clientNames: "Alex Rivera and Jordan Rivera",
      propertyAddress: "18 Willow Bend, Ridgewood, NJ 07450",
      block: "4102",
      lot: "17",
      purchasePrice: "$875,000.00",
      deposit: "$87,500.00",
      closingDate: "February 6, 2027",
      opposingCounsel: "Taylor Brennan, Esq., Brennan Sample Law",
      titleCompany: "North Jersey Sample Title Agency",
      municipality: "Ridgewood",
      county: "Bergen",
    },
    existingFiles: {
      "C&R": ["4811-AR-letter.pdf"],
      Title: [],
      Inspections: ["Inspection-Report.pdf"],
      Agreement: ["Fully-Executed-Contract.pdf"],
      Closing: [],
      "2. Drafts": ["Buyer-Rider-v3.docx"],
    },
  },
  {
    number: "4790",
    title: "Sample Seller — 42 Orchard Lane, Wyckoff",
    practice: "real-estate",
    side: "seller",
    status: "Inspection response pending; closing targeted",
    site: "RealEstateFiles",
    folderName: "4790 - Sample Seller - 42 Orchard Lane, Wyckoff",
    sharePointUrl: `${reSite}/Shared%20Documents/4790%20-%20Sample%20Seller%20-%2042%20Orchard%20Lane%2C%20Wyckoff`,
    practicePantherUrl: pp("4790"),
    practicePantherId: ppId("4790"),
    source: "sample",
    events: [
      { id: "evt-4790-insp", subject: "Buyer inspection response due", start: "December 18, 2026 5:00 PM" },
      { id: "evt-4790-close", subject: "Estimated closing", start: "January 28, 2027 11:00 AM", location: "Garden State Sample Title" },
    ],
    dates: {
      arConcluded: "November 19, 2026",
      deposit: "November 24, 2026",
      inspections: "December 18, 2026",
      mortgageCommitment: "January 9, 2027",
      estimatedClosing: "January 28, 2027",
    },
    contacts: [
      { role: "client", name: "Samir Patel", email: "samir.patel@example.com", phone: "(201) 555-0166" },
      { role: "client", name: "Leela Patel", email: "leela.patel@example.com" },
      { role: "realtor", name: "Chris Nolan", email: "chris.nolan@example.com", org: "Sample Wyckoff Homes" },
      { role: "title", name: "Garden State Sample Title", email: "orders@example.com", org: "Garden State Sample Title" },
      { role: "lender", name: "Buyer's lender (via counsel)", email: "lenderdesk@example.com", org: "Sample Home Mortgage" },
      { role: "opposing", name: "Riley Chen, Esq.", email: "rchen@example.com", org: "Chen Sample LLP" },
    ],
    fields: {
      clientNames: "Samir Patel and Leela Patel",
      propertyAddress: "42 Orchard Lane, Wyckoff, NJ 07481",
      block: "228",
      lot: "6.01",
      purchasePrice: "$1,125,000.00",
      deposit: "$112,500.00",
      closingDate: "January 28, 2027",
      opposingCounsel: "Riley Chen, Esq., Chen Sample LLP",
      titleCompany: "Garden State Sample Title",
      municipality: "Wyckoff",
      county: "Bergen",
    },
    existingFiles: {
      "C&R": ["4790-seller-AR.pdf"],
      Title: ["Title-Commitment.pdf"],
      Inspections: ["Buyer-Inspection-Request.pdf"],
      Agreement: ["Contract-of-Sale.pdf"],
      Closing: [],
      "2. Drafts": ["Seller-Rider-v2.docx"],
    },
  },
  {
    number: "4822",
    title: "Estate of Sample Decedent — probate",
    practice: "estate",
    side: "estate",
    status: "Probate filed; letters testamentary pending",
    site: "EstateProbate",
    folderName: "4822 - Estate of Sample Decedent",
    sharePointUrl: `${estateSite}/Shared%20Documents/4822%20-%20Estate%20of%20Sample%20Decedent`,
    practicePantherUrl: pp("4822"),
    practicePantherId: ppId("4822"),
    source: "sample",
    events: [
      { id: "evt-4822-surr", subject: "Surrogate probate appointment", start: "January 8, 2027 10:30 AM", location: "Bergen County Surrogate" },
    ],
    dates: {
      signing: "December 3, 2026",
      estimatedClosing: "Surrogate appointment expected January 2027",
    },
    contacts: [
      { role: "client", name: "Morgan Hale, Executor", email: "morgan.hale@example.com", phone: "(201) 555-0118" },
      { role: "other", name: "Bergen County Surrogate (sample)", email: "surrogate@example.com" },
    ],
    fields: {
      clientNames: "Morgan Hale, Executor",
      propertyAddress: "9 Sample Court, Waldwick, NJ 07463",
      block: "12",
      lot: "4",
      purchasePrice: "N/A",
      deposit: "N/A",
      closingDate: "N/A",
      opposingCounsel: "N/A",
      titleCompany: "N/A",
      municipality: "Waldwick",
      county: "Bergen",
    },
    existingFiles: {
      "C&R": [],
      Title: [],
      Inspections: [],
      Agreement: [],
      Closing: [],
      "2. Drafts": ["Will-draft-v2.docx", "Old Drafts/Will-draft-v1.docx"],
    },
  },
  {
    number: "4835",
    title: "Sample Planning — Advance Directive and Will",
    practice: "estate",
    side: "planning",
    status: "Drafts out for client review",
    site: "EstateProbate",
    folderName: "4835 - Sample Planning - Alvarez",
    sharePointUrl: `${estateSite}/Shared%20Documents/4835%20-%20Sample%20Planning%20-%20Alvarez`,
    practicePantherUrl: pp("4835"),
    practicePantherId: ppId("4835"),
    source: "sample",
    events: [
      { id: "evt-4835-sign", subject: "Estate planning signing", start: "January 14, 2027 2:00 PM", location: "Waldwick office" },
    ],
    dates: {
      signing: "January 14, 2027",
    },
    contacts: [
      { role: "client", name: "Sofia Alvarez", email: "sofia.alvarez@example.com", phone: "(201) 555-0177" },
    ],
    fields: {
      clientNames: "Sofia Alvarez",
      propertyAddress: "N/A",
      block: "N/A",
      lot: "N/A",
      purchasePrice: "N/A",
      deposit: "N/A",
      closingDate: "N/A",
      opposingCounsel: "N/A",
      titleCompany: "N/A",
      municipality: "N/A",
      county: "Bergen",
    },
    existingFiles: {
      "C&R": [],
      Title: [],
      Inspections: [],
      Agreement: [],
      Closing: [],
      "2. Drafts": ["Advance-Directive-draft.docx"],
    },
  },
  {
    number: "4708",
    title: "Sample Lease — 9 Franklin Place, Unit 2",
    practice: "lease",
    side: "landlord",
    status: "Lease comments outstanding",
    site: "Lease",
    folderName: "4708 - Sample Lease - 9 Franklin Place Unit 2",
    sharePointUrl: `${leaseSite}/Shared%20Documents/4708%20-%20Sample%20Lease%20-%209%20Franklin%20Place%20Unit%202`,
    practicePantherUrl: pp("4708"),
    practicePantherId: ppId("4708"),
    source: "sample",
    events: [
      { id: "evt-4708-start", subject: "Lease commencement", start: "February 1, 2027 9:00 AM", location: "9 Franklin Place, Unit 2" },
    ],
    dates: {
      estimatedClosing: "Lease commencement February 1, 2027",
    },
    contacts: [
      { role: "client", name: "Harbor Sample Holdings LLC", email: "leasing@example.com" },
      { role: "opposing", name: "Tenant counsel (sample)", email: "tenantcounsel@example.com" },
    ],
    fields: {
      clientNames: "Harbor Sample Holdings LLC",
      propertyAddress: "9 Franklin Place, Unit 2, Waldwick, NJ 07463",
      block: "55",
      lot: "2",
      purchasePrice: "N/A",
      deposit: "Security deposit $3,600.00",
      closingDate: "February 1, 2027",
      opposingCounsel: "Tenant counsel (sample)",
      titleCompany: "N/A",
      municipality: "Waldwick",
      county: "Bergen",
    },
    existingFiles: {
      "C&R": [],
      Title: [],
      Inspections: [],
      Agreement: ["Draft-Lease.pdf"],
      Closing: [],
      "2. Drafts": ["Lease-rider.docx"],
    },
  },
];

export const SAMPLE_EMAILS: SampleEmail[] = [
  {
    id: "mail-4811-inspect",
    folder: "inbox",
    from: "Priya Shah <priya.shah@example.com>",
    to: ["tejas@kapadialaw.com"],
    cc: ["alex.rivera@example.com"],
    subject: "4811 — Inspection Report — 18 Willow Bend, Ridgewood, NJ",
    received: "December 21, 2026 4:12 PM",
    bodyText:
      "Tejas,\n\nAttached is the inspection report for 18 Willow Bend. Please review and let us know the buyer repair requests. The PDF packet is large.\n\nPriya Shah\nSample Ridge Realty",
    bodyHtml:
      "<p>Tejas,</p><p>Attached is the inspection report for 18 Willow Bend. Please review and let us know the buyer repair requests. The PDF packet is large.</p><p>Priya Shah<br>Sample Ridge Realty</p>",
    attachments: [
      { id: "att-inspect", name: "Inspection-Report.pdf", sizeBytes: 2_400_000, contentType: "application/pdf" },
      { id: "att-photos", name: "Inspection-Photos.pdf", sizeBytes: 28_400_000, contentType: "application/pdf" },
    ],
  },
  {
    id: "mail-4790-ar",
    folder: "inbox",
    from: "Riley Chen, Esq. <rchen@example.com>",
    to: ["tejas@kapadialaw.com"],
    cc: ["samir.patel@example.com"],
    subject: "4790 — Seller Attorney Review Response — 42 Orchard Lane, Wyckoff",
    received: "December 17, 2026 11:05 AM",
    bodyText:
      "Counsel,\n\nPlease see our response to the seller rider. We can discuss the inspection items after your clients review.\n\nRiley Chen, Esq.",
    bodyHtml:
      "<p>Counsel,</p><p>Please see our response to the seller rider. We can discuss the inspection items after your clients review.</p><p>Riley Chen, Esq.</p>",
    attachments: [
      { id: "att-rider", name: "Buyer-Rider-Response.docx", sizeBytes: 84_000, contentType: "application/vnd.openxmlformats-officedocument.wordprocessingml.document" },
    ],
  },
  {
    id: "mail-4822-probate",
    folder: "inbox",
    from: "Morgan Hale <morgan.hale@example.com>",
    to: ["support@kapadialaw.com"],
    cc: [],
    subject: "4822 — Estate of Sample Decedent — death certificate copy",
    received: "December 16, 2026 9:40 AM",
    bodyText:
      "Please find enclosed a copy of the death certificate for the estate file. Thank you for filing the probate papers.",
    bodyHtml:
      "<p>Please find enclosed a copy of the death certificate for the estate file. Thank you for filing the probate papers.</p>",
    attachments: [
      { id: "att-dc", name: "Death-Certificate-Sample.pdf", sizeBytes: 420_000, contentType: "application/pdf" },
    ],
  },
  {
    id: "mail-compose-guard",
    folder: "compose",
    from: "tejas@kapadialaw.com",
    to: ["alex.rivera@example.com"],
    cc: ["associate@kapadialaw.com"],
    subject: "4811 — Buyer next steps [INSERT CLOSING DATE]",
    received: "Draft",
    bodyText:
      "Dear Alex and Jordan,\n\nPlease find attached the inspection summary. The deposit is TBD. Closing is scheduled for [INSERT].\n\nVery truly yours,",
    bodyHtml:
      "<p>Dear Alex and Jordan,</p><p>Please find attached the inspection summary. The deposit is <span style=\"background:yellow\">TBD</span>. Closing is scheduled for [INSERT].</p><p>Very truly yours,</p>",
    attachments: [],
  },
];

export const SAMPLE_WORD_DOCS: Record<string, { title: string; html: string; matterNumber: string }> = {
  "buyer-rider": {
    title: "Buyer Rider draft — Matter 4811",
    matterNumber: "4811",
    html: `<h1 style="text-align:center">BUYER'S RIDER</h1>
<p>This Rider is annexed to the Contract of Sale between <strong>[CLIENT NAME]</strong> ("Buyer") and the Seller named therein, for the property at <strong>[PROPERTY ADDRESS]</strong>, Block [BLOCK], Lot [LOT], in the [MUNICIPALITY] of [COUNTY] County, New Jersey.</p>
<p>Purchase Price: [PURCHASE PRICE]. Initial deposit: [DEPOSIT]. Closing date: [CLOSING DATE].</p>
<p>Seller's attorney: [OPPOSING COUNSEL]. Title will be examined by [TITLE COMPANY].</p>
<p>Matter No. [MATTER NUMBER]. Additional terms: <span style="background:yellow">TBD</span>.</p>
<p>Buyer shall have the right to inspect the premises as set forth in the Contract.</p>`,
  },
  "seller-rider": {
    title: "Seller Rider draft — Matter 4790",
    matterNumber: "4790",
    html: `<h1 style="text-align:center">SELLER'S RIDER</h1>
<p>Seller: [CLIENT NAME]. Property: [PROPERTY ADDRESS], Block [BLOCK], Lot [LOT].</p>
<p>Price [PURCHASE PRICE]; deposit [DEPOSIT]; closing [CLOSING DATE].</p>
<p>Buyer's counsel: [OPPOSING COUNSEL]. Title company: [TITLE COMPANY].</p>
<p>Seller shall deliver the premises broom clean. <span style="background:yellow">[INSERT FUEL ADJUSTMENT]</span></p>`,
  },
  "advance-directive": {
    title: "Advance Directive draft — Matter 4835",
    matterNumber: "4835",
    html: `<h1 style="text-align:center">ADVANCE DIRECTIVE FOR HEALTH CARE</h1>
<p>I, [CLIENT NAME], of Bergen County, New Jersey, make this Advance Directive.</p>
<p>Health care representative: <span style="background:yellow">[INSERT NAME]</span>.</p>
<p>Pregnancy: [PREGNANCY CLAUSE]</p>
<p>Signed at Waldwick, New Jersey.</p>`,
  },
};

export const SAMPLE_OUR_RIDER = `1. Attorney Review. This Contract is subject to attorney review under New Jersey practice.
2. Inspection. Buyer may inspect the premises within ten (10) days after attorney review concludes. Seller shall provide reasonable access.
3. Mortgage Contingency. Buyer shall apply for a mortgage of $700,000 within five (5) days. If Buyer does not receive a commitment by the commitment date, Buyer may cancel.
4. Closing. Closing shall occur on or about February 6, 2027, at the office of the title company or as counsel agree.
5. Smoke and Carbon Monoxide. Seller shall comply with municipal smoke detector and carbon monoxide requirements.`;

export const SAMPLE_OPPOSING_REDLINE = `1. Attorney Review. This Contract is subject to attorney review under New Jersey practice.
2. Inspection. Buyer may inspect the premises within seven (7) days after attorney review concludes. Seller shall provide reasonable access upon 24 hours' notice.
3. Mortgage Contingency. Buyer shall apply for a mortgage of $700,000 within five (5) days. If Buyer does not receive a commitment by the commitment date, Buyer may cancel, and the deposit shall be returned.
4. Closing. Closing shall occur on or about February 6, 2027, at the office of the title company or as counsel agree.
6. Lead Paint. Seller shall provide the federal lead-based paint disclosure before attorney review ends.`;

export const SEED_CLAUSES: Clause[] = [
  {
    id: "br-ar",
    category: "NJ Buyer Rider",
    title: "Attorney Review Acknowledgment",
    body: "The parties acknowledge that this Contract is subject to a three (3) business-day attorney review period under New Jersey law. During that period, either party's attorney may disapprove the Contract or propose modifications. If neither attorney disapproves the Contract in writing within the attorney review period, the Contract shall become binding.",
  },
  {
    id: "br-inspect",
    category: "NJ Buyer Rider",
    title: "Inspection Contingency",
    body: "Buyer shall have the right to obtain a home inspection, radon test, and wood-destroying insect inspection of the premises. Buyer shall notify Seller in writing of any requested repairs or credits within the inspection period. If the parties cannot agree in writing, either party may cancel the Contract and the deposit shall be returned to Buyer.",
  },
  {
    id: "br-mortgage",
    category: "NJ Buyer Rider",
    title: "Mortgage Contingency",
    body: "Buyer's obligation to close is contingent upon Buyer obtaining a written mortgage commitment in the amount and on the terms set forth in the Contract. Buyer shall apply promptly and pursue the application diligently. If Buyer does not receive a commitment by the mortgage commitment date, Buyer may cancel this Contract by written notice, and the deposit shall be returned.",
  },
  {
    id: "br-survey",
    category: "NJ Buyer Rider",
    title: "Survey and Municipal Compliance",
    body: "Buyer may obtain a survey of the premises. Seller shall, at or before closing, comply with all municipal smoke-detector, carbon-monoxide, and certificate-of-occupancy requirements applicable to the sale, and shall deliver any required certificates to Buyer or the title company.",
  },
  {
    id: "sr-as-is",
    category: "NJ Seller Rider",
    title: "Condition of Premises",
    body: "Except as otherwise expressly set forth in this Contract or in a written inspection agreement, Buyer acknowledges that Buyer has inspected the premises or has had the opportunity to do so, and accepts the premises in its present condition, ordinary wear and tear excepted, as of the date of closing.",
  },
  {
    id: "sr-fuel",
    category: "NJ Seller Rider",
    title: "Fuel and Utility Adjustments",
    body: "Heating fuel oil or propane remaining in the tank at closing shall be adjusted at the prevailing retail price, based on a reading taken within forty-eight (48) hours of closing. Water, sewer, and municipal charges shall be apportioned as of the closing date.",
  },
  {
    id: "sr-tenancy",
    category: "NJ Seller Rider",
    title: "Delivery of Possession",
    body: "Seller shall deliver exclusive possession of the premises at closing, vacant and broom clean, free of occupants and Seller's personal property, unless the Contract expressly provides for a tenancy or post-closing occupancy agreement signed by both parties.",
  },
  {
    id: "insp-request",
    category: "Inspection Requests",
    title: "Buyer Inspection Request Letter",
    body: "Following the inspection of the premises, Buyer requests that Seller, at Seller's sole cost, complete the following before closing: (1) repair or replace the items identified in the inspection report as safety concerns; (2) provide paid invoices and any transferable warranties; and (3) confirm that all work will be performed by licensed contractors where required. Buyer reserves all rights under the Contract if the parties do not reach a written inspection agreement.",
  },
  {
    id: "insp-credit",
    category: "Inspection Requests",
    title: "Inspection Credit in Lieu of Repair",
    body: "In lieu of Seller performing the requested repairs, Buyer will accept a credit at closing in the agreed amount, to be reflected on the closing disclosure and settlement statement. The credit shall not affect any other term of the Contract.",
  },
  {
    id: "est-will-residue",
    category: "NJ Estate Planning",
    title: "Residuary Estate",
    body: "I give all the rest, residue, and remainder of my estate, of whatever kind and wherever located, to my spouse, if my spouse survives me. If my spouse does not survive me, I give my residuary estate to my then-living descendants, per stirpes.",
  },
  {
    id: "est-executor",
    category: "NJ Estate Planning",
    title: "Executor Appointment",
    body: "I appoint my spouse as Executor of this Will. If my spouse fails to qualify or ceases to serve, I appoint the alternate Executor named in this Will. I direct that no bond or other security be required of any Executor in any jurisdiction.",
  },
  {
    id: "est-poa",
    category: "NJ Estate Planning",
    title: "Durable Power of Attorney — Durability",
    body: "This Power of Attorney shall not be affected by my subsequent disability or incapacity, and shall remain effective until revoked by me in a writing signed while I have capacity, or until my death. My agent shall have the authority set forth in this instrument and under New Jersey law.",
  },
  {
    id: "est-ad-general",
    category: "NJ Estate Planning",
    title: "Advance Directive — Health Care Representative",
    body: "I appoint the person named in this Advance Directive as my health care representative to make health care decisions for me if I lack capacity, in consultation with my attending physician, consistent with my wishes as stated in this document and otherwise in my best interests.",
  },
  {
    id: "est-ad-pregnancy",
    category: "NJ Estate Planning",
    title: "Pregnancy Clause — Women's Advance Directive",
    body: "If I am pregnant at the time a decision is to be made under this Advance Directive, I direct that my health care representative and attending physician consider both my wishes and the likelihood of a live birth. Life-sustaining treatment shall not be withheld or withdrawn solely because of my pregnancy unless my attending physician determines, in writing, that the treatment will not permit the fetus to develop to the point of live birth, or that continued treatment would physically harm me or prolong severe pain that cannot be relieved by medication. This paragraph shall be reviewed with the client and conformed to the client's specific instructions before signing.",
  },
  {
    id: "est-hipaa",
    category: "NJ Estate Planning",
    title: "HIPAA Authorization",
    body: "I authorize any health care provider to release my protected health information to my health care representative and to the alternate named in this Advance Directive, so that they may carry out the authority granted herein. This authorization is intended to comply with HIPAA.",
  },
];
