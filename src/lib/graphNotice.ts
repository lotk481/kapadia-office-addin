export const GRAPH_SIGNED_OUT_NOTICE =
  "Sample data: Microsoft 365 is not signed in. Matter lookup and filing use labeled sample records until you sign in with a firm account.";

/** The Connection page Graph notice follows the current token, including a silent sign-in after first render. */
export function graphConnectionNotice(account: string | null, liveMail: boolean, liveMatters: boolean): string | null {
  if (account || liveMail || liveMatters) return null;
  return GRAPH_SIGNED_OUT_NOTICE;
}
