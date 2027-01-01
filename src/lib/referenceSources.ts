import { FIRM_HOSTNAME } from "./firmConfig";

export type ReferenceSource = {
  id: string;
  label: string;
  kind: "sharepoint-site" | "sharepoint-list" | "sharepoint-folder" | "matter-folder";
  url: string;
};

/** Default reference data. Edit public/reference-sources.json to change this list without a code change. */
export const DEFAULT_REFERENCE_SOURCES: ReferenceSource[] = [
  {
    id: "realestate-templates",
    label: "RealEstateFiles templates",
    kind: "sharepoint-folder",
    url: `https://${FIRM_HOSTNAME}/sites/RealEstateFiles/Shared Documents/Templates`,
  },
  {
    id: "case-milestones",
    label: "Case Milestones",
    kind: "sharepoint-list",
    url: `https://${FIRM_HOSTNAME}/sites/RealEstateFiles/Lists/Case Milestones`,
  },
  {
    id: "realestate-site",
    label: "RealEstateFiles",
    kind: "sharepoint-site",
    url: `https://${FIRM_HOSTNAME}/sites/RealEstateFiles`,
  },
  {
    id: "matter-folder",
    label: "Current matter folder",
    kind: "matter-folder",
    url: "",
  },
];

export async function loadReferenceSources(): Promise<ReferenceSource[]> {
  if (typeof fetch === "undefined") return DEFAULT_REFERENCE_SOURCES;
  try {
    const base = process.env.NEXT_PUBLIC_BASE_PATH ?? "/kapadia-office-addin";
    const response = await fetch(`${base}/reference-sources.json`, { cache: "no-store" });
    if (!response.ok) return DEFAULT_REFERENCE_SOURCES;
    const json = (await response.json()) as { sources?: ReferenceSource[] };
    return Array.isArray(json.sources) && json.sources.length ? json.sources : DEFAULT_REFERENCE_SOURCES;
  } catch {
    return DEFAULT_REFERENCE_SOURCES;
  }
}
