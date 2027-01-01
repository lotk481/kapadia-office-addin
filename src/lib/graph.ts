const GRAPH = "https://graph.microsoft.com/v1.0";
const TOKEN_HOST = "login.microsoftonline.com";

export function graphConfigured(): boolean {
  return Boolean(
    process.env.AZURE_TENANT_ID?.trim() &&
      process.env.AZURE_CLIENT_ID?.trim() &&
      process.env.AZURE_CLIENT_SECRET?.trim(),
  );
}

function tenantId(): string {
  const tenant = process.env.AZURE_TENANT_ID?.trim() ?? "";
  if (!/^[a-zA-Z0-9.-]+$/.test(tenant)) {
    throw new Error("AZURE_TENANT_ID is not a valid tenant identifier");
  }
  return tenant;
}

async function getToken(): Promise<string> {
  const body = new URLSearchParams({
    client_id: process.env.AZURE_CLIENT_ID!.trim(),
    client_secret: process.env.AZURE_CLIENT_SECRET!.trim(),
    scope: "https://graph.microsoft.com/.default",
    grant_type: "client_credentials",
  });
  const res = await fetch(`https://${TOKEN_HOST}/${tenantId()}/oauth2/v2.0/token`, {
    method: "POST",
    headers: { "content-type": "application/x-www-form-urlencoded" },
    body,
  });
  if (!res.ok) {
    throw new Error(`Microsoft identity token request failed (${res.status})`);
  }
  const json = (await res.json()) as { access_token?: string };
  if (!json.access_token) throw new Error("Microsoft identity token response had no access token");
  return json.access_token;
}

async function graphGet(path: string): Promise<unknown> {
  if (!path.startsWith("/")) throw new Error("Graph path must be relative");
  const token = await getToken();
  const res = await fetch(`${GRAPH}${path}`, {
    headers: { authorization: `Bearer ${token}` },
  });
  if (!res.ok) throw new Error(`Graph request failed (${res.status})`);
  return res.json();
}

export async function graphStatus(): Promise<{
  configured: boolean;
  reachable: boolean;
  sites: { name: string; ok: boolean; detail: string }[];
  detail: string;
}> {
  if (!graphConfigured()) {
    return {
      configured: false,
      reachable: false,
      sites: [],
      detail: "Microsoft Graph credentials are not set. The add-in is using sample NJ matters.",
    };
  }
  const sites = [
    { name: "RealEstateFiles", path: "/sites/kapadialaw.sharepoint.com:/sites/RealEstateFiles" },
    { name: "Lease", path: "/sites/kapadialaw.sharepoint.com:/sites/Lease" },
    { name: "EstateProbate", path: "/sites/kapadialaw.sharepoint.com:/sites/EstateProbate" },
  ];
  const results = [];
  for (const site of sites) {
    try {
      await graphGet(site.path);
      results.push({ name: site.name, ok: true, detail: "Connected" });
    } catch (error) {
      results.push({
        name: site.name,
        ok: false,
        detail: error instanceof Error ? error.message : "Unreachable",
      });
    }
  }
  const reachable = results.every((r) => r.ok);
  return {
    configured: true,
    reachable,
    sites: results,
    detail: reachable
      ? "Microsoft Graph is connected to the firm SharePoint sites."
      : "Credentials are set, but one or more SharePoint sites could not be reached. Sample data remains available.",
  };
}

export async function uploadToSharePoint(opts: {
  site: string;
  folderPath: string;
  filename: string;
  content: Buffer;
  contentType: string;
}): Promise<void> {
  const allowed = new Set(["RealEstateFiles", "Lease", "EstateProbate"]);
  if (!allowed.has(opts.site)) throw new Error("Unknown SharePoint site");
  if (opts.filename.includes("..") || opts.folderPath.includes("..")) {
    throw new Error("Invalid path");
  }
  const token = await getToken();
  const site = (await graphGet(`/sites/kapadialaw.sharepoint.com:/sites/${opts.site}`)) as { id: string };
  const encoded = `${opts.folderPath}/${opts.filename}`
    .split("/")
    .map(encodeURIComponent)
    .join("/");
  const res = await fetch(`${GRAPH}/sites/${site.id}/drive/root:/${encoded}:/content`, {
    method: "PUT",
    headers: {
      authorization: `Bearer ${token}`,
      "content-type": opts.contentType || "application/octet-stream",
    },
    body: new Uint8Array(opts.content),
  });
  if (!res.ok) throw new Error(`SharePoint upload failed (${res.status})`);
}
