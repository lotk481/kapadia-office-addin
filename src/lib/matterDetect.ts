import { SAMPLE_MATTERS } from "./sampleData";
import type { Matter } from "./types";

const YEAR = /^(19|20)\d{2}$/;

export function extractMatterNumbers(text: string): string[] {
  const matches = text.match(/\b\d{4}\b/g) ?? [];
  return [...new Set(matches.filter((n) => !YEAR.test(n)))];
}

export function findMatterByNumber(number: string, matters: Matter[] = SAMPLE_MATTERS): Matter | undefined {
  return matters.find((m) => m.number === number);
}

export function findMatterByAddress(text: string, matters: Matter[] = SAMPLE_MATTERS): Matter | undefined {
  const hay = text.toLowerCase();
  return matters.find((m) => {
    const addr = m.fields.propertyAddress.toLowerCase();
    if (addr === "n/a") return false;
    const street = addr.split(",")[0]?.trim();
    return Boolean(street && hay.includes(street));
  });
}

export function detectMatter(text: string, matters: Matter[] = SAMPLE_MATTERS): Matter | undefined {
  for (const num of extractMatterNumbers(text)) {
    const hit = findMatterByNumber(num, matters);
    if (hit) return hit;
  }
  return findMatterByAddress(text, matters);
}
