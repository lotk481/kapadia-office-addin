import { sql } from "./db";
import { SAMPLE_MATTERS } from "./sampleData";
import {
  mapPracticePantherMatter,
  type PpContact,
  type PpEvent,
  type PpMatter,
  type PpRelationship,
} from "./practicePantherMap";
import type { Matter } from "./types";

const API_BASE = "https://app.practicepanther.com/api/v2";
const AUTHORIZE_URL = "https://app.practicepanther.com/OAuth/Authorize";
const TOKEN_URL = "https://app.practicepanther.com/OAuth/Token";
const USER_AGENT = "KapadiaLaw-OfficeAddin/1.0";
const TOKEN_ROW = "firm";

export interface PracticePantherStatus {
  connected: boolean;
  mode: "live" | "sample";
  method: "oauth" | "bearer" | "none";
  detail: string;
  oauthReady: boolean;
}

function env(name: string): string {
  return process.env[name]?.trim() ?? "";
}

export function oauthConfigured(): boolean {
  return Boolean(env("PRACTICEPANTHER_CLIENT_ID") && env("PRACTICEPANTHER_CLIENT_SECRET"));
}

async function storedToken(): Promise<{ access_token: string; refresh_token: string | null; expires_at: string | null } | null> {
  const rows = await sql<{ access_token: string; refresh_token: string | null; expires_at: string | null }>(
    "select access_token, refresh_token, expires_at from practicepanther_tokens where id = $1",
    [TOKEN_ROW],
  );
  return rows[0] ?? null;
}

export async function saveTokens(access: string, refresh: string | null, expiresIn?: number) {
  const expires = expiresIn ? new Date(Date.now() + expiresIn * 1000).toISOString() : null;
  await sql(
    `insert into practicepanther_tokens (id, access_token, refresh_token, expires_at, updated_at)
     values ($1, $2, $3, $4, now())
     on conflict (id) do update set access_token = excluded.access_token, refresh_token = excluded.refresh_token, expires_at = excluded.expires_at, updated_at = now()`,
    [TOKEN_ROW, access, refresh, expires],
  );
}

export async function clearTokens() {
  await sql("delete from practicepanther_tokens where id = $1", [TOKEN_ROW]);
}

async function refreshIfNeeded(
  row: { access_token: string; refresh_token: string | null; expires_at: string | null },
  persistRefresh = true,
) {
  if (!row.refresh_token || !row.expires_at || !oauthConfigured()) return row.access_token;
  if (new Date(row.expires_at).getTime() - Date.now() > 5 * 60 * 1000) return row.access_token;
  if (!persistRefresh) return row.access_token;
  const body = new URLSearchParams({
    grant_type: "refresh_token",
    refresh_token: row.refresh_token,
    client_id: env("PRACTICEPANTHER_CLIENT_ID"),
    client_secret: env("PRACTICEPANTHER_CLIENT_SECRET"),
  });
  const res = await fetch(TOKEN_URL, {
    method: "POST",
    headers: {
      "content-type": "application/x-www-form-urlencoded",
      "user-agent": USER_AGENT,
    },
    body,
  });
  if (!res.ok) return row.access_token;
  const json = (await res.json()) as { access_token?: string; refresh_token?: string; expires_in?: number };
  if (!json.access_token) return row.access_token;
  await saveTokens(json.access_token, json.refresh_token ?? row.refresh_token, json.expires_in);
  return json.access_token;
}

export async function getAccessToken(
  options: { persistRefresh?: boolean } = {},
): Promise<{ token: string; method: "oauth" | "bearer" } | null> {
  const stored = await storedToken();
  if (stored?.access_token) {
    return {
      token: await refreshIfNeeded(stored, options.persistRefresh !== false),
      method: stored.refresh_token ? "oauth" : "bearer",
    };
  }
  const bearer = env("PRACTICEPANTHER_API_TOKEN");
  if (bearer) return { token: bearer, method: "bearer" };
  return null;
}

export async function practicePantherStatus(
  options: { persistRefresh?: boolean } = {},
): Promise<PracticePantherStatus> {
  const auth = await getAccessToken(options);
  if (!auth) {
    return {
      connected: false,
      mode: "sample",
      method: "none",
      oauthReady: oauthConfigured(),
      detail: "PracticePanther is not connected. Outlook and Word are using sample PracticePanther matters.",
    };
  }
  try {
    await ppGet("/users/me", auth.token);
    return {
      connected: true,
      mode: "live",
      method: auth.method,
      oauthReady: oauthConfigured(),
      detail: "PracticePanther is connected. Matter details, contacts, and calendar events are live.",
    };
  } catch (error) {
    return {
      connected: false,
      mode: "sample",
      method: auth.method,
      oauthReady: oauthConfigured(),
      detail: error instanceof Error ? error.message : "PracticePanther could not be reached. Sample matters remain available.",
    };
  }
}

async function ppGet<T>(path: string, token: string): Promise<T> {
  if (!path.startsWith("/")) throw new Error("PracticePanther path must be relative");
  const res = await fetch(`${API_BASE}${path}`, {
    headers: {
      authorization: `Bearer ${token}`,
      "user-agent": USER_AGENT,
      accept: "application/json",
    },
  });
  if (!res.ok) throw new Error(`PracticePanther request failed (${res.status})`);
  return (await res.json()) as T;
}

export function authorizeUrl(redirectUri: string, state: string): string {
  const url = new URL(AUTHORIZE_URL);
  url.searchParams.set("response_type", "code");
  url.searchParams.set("client_id", env("PRACTICEPANTHER_CLIENT_ID"));
  url.searchParams.set("redirect_uri", redirectUri);
  url.searchParams.set("state", state);
  return url.toString();
}

export async function exchangeCode(code: string, redirectUri: string) {
  const body = new URLSearchParams({
    grant_type: "authorization_code",
    code,
    client_id: env("PRACTICEPANTHER_CLIENT_ID"),
    client_secret: env("PRACTICEPANTHER_CLIENT_SECRET"),
    redirect_uri: redirectUri,
  });
  const res = await fetch(TOKEN_URL, {
    method: "POST",
    headers: {
      "content-type": "application/x-www-form-urlencoded",
      "user-agent": USER_AGENT,
    },
    body,
  });
  if (!res.ok) throw new Error(`PracticePanther token exchange failed (${res.status})`);
  const json = (await res.json()) as { access_token?: string; refresh_token?: string; expires_in?: number };
  if (!json.access_token) throw new Error("PracticePanther token response had no access token");
  await saveTokens(json.access_token, json.refresh_token ?? null, json.expires_in);
}

export async function listMatters(
  search = "",
  options: { persistRefresh?: boolean } = {},
): Promise<{ mode: "live" | "sample"; matters: Matter[] }> {
  const auth = await getAccessToken(options);
  if (!auth) {
    const q = search.trim().toLowerCase();
    const matters = SAMPLE_MATTERS.filter((m) => !q || `${m.number} ${m.title} ${m.fields.propertyAddress}`.toLowerCase().includes(q));
    return { mode: "sample", matters };
  }
  const query = search.trim() ? `?search_text=${encodeURIComponent(search.trim())}` : "";
  const raw = await ppGet<PpMatter[] | { items?: PpMatter[] }>(`/matters${query}`, auth.token);
  const list = Array.isArray(raw) ? raw : raw.items ?? [];
  return {
    mode: "live",
    matters: list.map((matter) => mapPracticePantherMatter({ matter })),
  };
}

export async function getMatterDetail(
  idOrNumber: string,
  options: { persistRefresh?: boolean } = {},
): Promise<{ mode: "live" | "sample"; matter: Matter | null }> {
  const auth = await getAccessToken(options);
  if (!auth) {
    const matter = SAMPLE_MATTERS.find((m) => m.number === idOrNumber || m.practicePantherId === idOrNumber) ?? null;
    return { mode: "sample", matter };
  }
  let matter: PpMatter | null = null;
  if (/^[0-9a-f-]{36}$/i.test(idOrNumber)) {
    matter = await ppGet<PpMatter>(`/matters/${idOrNumber}`, auth.token);
  } else {
    const listed = await listMatters(idOrNumber, options);
    const hit = listed.matters.find((m) => m.number === idOrNumber);
    if (!hit) return { mode: "live", matter: null };
    matter = await ppGet<PpMatter>(`/matters/${hit.practicePantherId}`, auth.token);
  }
  const [relationships, events] = await Promise.all([
    ppGet<PpRelationship[]>(`/relationships?matter_id=${encodeURIComponent(matter.id)}`, auth.token).catch(() => []),
    ppGet<PpEvent[]>(`/events?matter_id=${encodeURIComponent(matter.id)}`, auth.token).catch(() => []),
  ]);
  const contactIds = [...new Set(relationships.map((r) => r.contact_ref?.id).filter(Boolean))] as string[];
  const contacts: PpContact[] = [];
  for (const id of contactIds.slice(0, 20)) {
    try {
      contacts.push(await ppGet<PpContact>(`/contacts/${id}`, auth.token));
    } catch {
      // Keep the relationship name even if the contact record cannot be read.
    }
  }
  return {
    mode: "live",
    matter: mapPracticePantherMatter({ matter, relationships, contacts, events }),
  };
}
