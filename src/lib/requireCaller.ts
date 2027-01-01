import { requireIdentity, type VerifiedIdentity } from "../../cursor/identity";

export async function requireCaller(request: Request): Promise<VerifiedIdentity | Response> {
  return requireIdentity(request);
}

export function refusePreviewWrite(identity: VerifiedIdentity): Response | null {
  if (identity.stage !== "preview") return null;
  return Response.json(
    { ok: false, error: "This preview cannot change saved firm data." },
    { status: 403, headers: { "cache-control": "private, no-store" } },
  );
}
