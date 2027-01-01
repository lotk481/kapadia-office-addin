/* eslint-disable @typescript-eslint/no-explicit-any */
"use client";

// GitHub Pages static shim.
// GitHub Pages serves plain files only, so the Next.js /api/* routes of the Grok Build
// deployment do not exist here. This component answers those calls inside the browser
// with the same sample-mode behaviour the server used when Graph / PracticePanther
// were not configured, so the panes never hit a 404 or crash on an HTML error page.
// Nothing secret is stored here: no client secret, no token, no client data.

import { useEffect } from "react";
import { SAMPLE_MATTERS, SEED_CLAUSES } from "@/lib/sampleData";
import { compressedSize, findDuplicateNames, isSharePointFolder, oversizedPdfs } from "@/lib/filing";
import { buildMatterPdf } from "@/lib/pdfExport";
import type { Clause } from "@/lib/types";

const CLAUSE_KEY = "kapadiaOffice.clauses.v1";
const BASE = process.env.NEXT_PUBLIC_BASE_PATH ?? "";

function json(body: unknown, status = 200): Response {
  return new Response(JSON.stringify(body), {
    status,
    headers: { "content-type": "application/json", "cache-control": "no-store" },
  });
}

function readClauses(): Clause[] {
  try {
    const raw = window.localStorage.getItem(CLAUSE_KEY);
    const parsed = raw ? JSON.parse(raw) : null;
    if (Array.isArray(parsed) && parsed.length) return parsed as Clause[];
  } catch {
    /* storage unavailable: fall back to seeds */
  }
  return SEED_CLAUSES;
}

function writeClauses(list: Clause[]) {
  try {
    window.localStorage.setItem(CLAUSE_KEY, JSON.stringify(list));
  } catch {
    /* ignore */
  }
}

async function readBody(input: RequestInfo | URL, init?: RequestInit): Promise<any> {
  try {
    if (init?.body && typeof init.body === "string") return JSON.parse(init.body);
    if (input instanceof Request) return await input.clone().json();
  } catch {
    /* empty body */
  }
  return {};
}

function searchMatters(q: string) {
  const needle = q.trim().toLowerCase();
  if (!needle) return SAMPLE_MATTERS;
  return SAMPLE_MATTERS.filter((m) =>
    [m.number, m.title, (m as any).fields?.propertyAddress, m.fields?.clientNames]
      .filter(Boolean)
      .some((v) => String(v).toLowerCase().includes(needle)),
  );
}

function fileSample(body: any): Response {
  const matter =
    SAMPLE_MATTERS.find((m) => m.number === body.matterNumber) ??
    (/^\d{3,6}$/.test(String(body.matterNumber ?? ""))
      ? {
          number: String(body.matterNumber),
          site: "RealEstateFiles",
          folderName: String(body.matterNumber),
          sharePointUrl: `https://kapadialaw.sharepoint.com/sites/RealEstateFiles/Shared%20Documents/${encodeURIComponent(String(body.matterNumber))}`,
          existingFiles: {} as Record<string, string[]>,
        }
      : null);
  if (!matter) return json({ ok: false, error: "Unknown matter" }, 400);
  if (!isSharePointFolder(body.folder)) return json({ ok: false, error: "Unknown folder" }, 400);
  if (!Array.isArray(body.files) || body.files.length === 0 || body.files.length > 20) {
    return json({ ok: false, error: "Select between 1 and 20 files" }, 400);
  }
  const existing: string[] = ((matter as any).existingFiles ?? {})[body.folder] ?? [];
  const duplicates = findDuplicateNames(body.files.map((f: any) => f.name), existing);
  const oversized = oversizedPdfs(body.files);
  const saved: { name: string; sizeBytes: number; compressed: boolean; renamed: boolean }[] = [];
  for (const file of body.files) {
    if (!file.name || file.name.includes("/") || file.name.includes("..")) {
      return json({ ok: false, error: "Invalid filename" }, 400);
    }
    let name = file.name;
    let size = file.sizeBytes;
    let compressed = false;
    let renamed = false;
    if (duplicates.includes(file.name)) {
      if (!body.allowDuplicateRename) {
        return json({
          ok: false,
          duplicates,
          oversized: oversized.map((f) => f.name),
          message: "Duplicate filenames are already in this SharePoint folder.",
        });
      }
      const stamp = new Date().toISOString().slice(0, 10);
      name = file.name.replace(/(\.[^.]+)?$/, `-${stamp}$1`);
      renamed = true;
    }
    if (oversized.some((f) => f.name === file.name)) {
      if (!body.compressOversized) {
        return json({
          ok: false,
          duplicates,
          oversized: oversized.map((f) => f.name),
          message: "One or more PDFs exceed 25 MB. Compress them before filing.",
        });
      }
      size = compressedSize(file.sizeBytes);
      compressed = true;
    }
    saved.push({ name, sizeBytes: size, compressed, renamed });
  }
  return json({
    ok: true,
    mode: "sample",
    destination: `${(matter as any).sharePointUrl}/${encodeURIComponent(body.folder)}`,
    saved,
  });
}

async function handle(path: string, url: URL, method: string, input: RequestInfo | URL, init?: RequestInit): Promise<Response> {
  if (path === "/api/graph/status") {
    return json({
      configured: false,
      reachable: false,
      sites: [],
      detail:
        "Sample data: Microsoft 365 is not signed in. Matter lookup and filing use labeled sample records until you sign in with a firm account.",
    });
  }
  if (path === "/api/practicepanther/status") {
    return json({
      connected: false,
      configured: false,
      detail:
        "Sample data: PracticePanther is not connected. Sample PracticePanther matters are in use until API access is approved.",
    });
  }
  if (path === "/api/practicepanther/matters") {
    const id = url.searchParams.get("id") ?? "";
    if (id) {
      const matter = SAMPLE_MATTERS.find((m) => m.number === id || (m as any).practicePantherId === id) ?? null;
      return json({ matter, mode: "sample" });
    }
    return json({ matters: searchMatters(url.searchParams.get("q") ?? ""), mode: "sample" });
  }
  if (path.startsWith("/api/practicepanther/")) {
    return json(
      {
        ok: false,
        error:
          "PracticePanther sign-in needs a server to hold the client secret, which static GitHub Pages cannot provide. Sample matters stay in use.",
      },
      501,
    );
  }
  if (path === "/api/clauses") {
    if (method === "GET") return json({ clauses: readClauses() });
    const body = await readBody(input, init);
    if (method === "PUT") {
      if (!body.id || !body.category || !body.title || !body.body) {
        return json({ error: "id, category, title, and body are required" }, 400);
      }
      const list = readClauses().filter((c) => c.id !== body.id);
      list.push({ id: body.id, category: body.category, title: body.title, body: body.body });
      writeClauses(list);
      return json({ ok: true });
    }
    if (method === "POST") {
      if (body.action !== "reset") return json({ error: "Unknown action" }, 400);
      writeClauses(SEED_CLAUSES);
      return json({ ok: true, clauses: SEED_CLAUSES });
    }
  }
  if (path === "/api/file" && method === "POST") {
    return fileSample(await readBody(input, init));
  }
  if (path === "/api/pdf" && method === "POST") {
    const body = await readBody(input, init);
    const title = String(body.title ?? "Kapadia Law document").slice(0, 200);
    const text = String(body.text ?? "").slice(0, 100000);
    const bytes = await buildMatterPdf({ title, body: text, watermark: Boolean(body.watermark) });
    return new Response(bytes as unknown as BodyInit, {
      headers: { "content-type": "application/pdf", "content-disposition": 'attachment; filename="kapadia-final.pdf"' },
    });
  }
  return json({ ok: false, error: `No static handler for ${method} ${path}` }, 404);
}

function install() {
  const w = window as any;
  if (w.__kapadiaStaticApi) return;
  w.__kapadiaStaticApi = true;
  const original = window.fetch.bind(window);
  window.fetch = async (input: RequestInfo | URL, init?: RequestInit) => {
    try {
      const raw = typeof input === "string" ? input : input instanceof URL ? input.href : input.url;
      const url = new URL(raw, window.location.href);
      if (url.origin === window.location.origin) {
        let path = url.pathname;
        if (BASE && path.startsWith(BASE + "/")) path = path.slice(BASE.length);
        if (path.startsWith("/api/")) {
          const method = (init?.method ?? (input instanceof Request ? input.method : "GET")).toUpperCase();
          return await handle(path, url, method, input, init);
        }
      }
    } catch (err) {
      console.warn("Kapadia static API shim error", err);
    }
    return original(input as any, init);
  };
}

if (typeof window !== "undefined") install();

export function StaticApiShim() {
  useEffect(() => {
    install();
    // Manifest download links pointed at server routes; point them at the static files.
    document.querySelectorAll<HTMLAnchorElement>('a[href*="/api/manifests/"]').forEach((a) => {
      const href = a.getAttribute("href") ?? "";
      const which = href.endsWith("/word") ? "word" : "outlook";
      a.setAttribute("href", `${BASE}/manifest-${which}.xml`);
      a.setAttribute("download", `manifest-${which}.xml`);
    });
  }, []);
  return null;
}
