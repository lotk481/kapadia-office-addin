"use client";

import {
  FIRM_TENANT_ID,
  MAIL_CLIENT_ID,
  MAIL_SCOPES,
  SHAREPOINT_CLIENT_ID,
  SHAREPOINT_READ_SCOPES,
  SHAREPOINT_WRITE_SCOPES,
  isConsumerAccount,
  redirectUri,
} from "./firmConfig";

type TokenResult = {
  accessToken: string;
  account?: { username?: string; name?: string } | null;
  expiresOn?: Date | null;
};

type MsalAccount = { username?: string; name?: string };

type MsalApp = {
  initialize?: () => Promise<void>;
  getAllAccounts: () => MsalAccount[];
  acquireTokenSilent: (request: { scopes: string[]; account: MsalAccount }) => Promise<TokenResult>;
  acquireTokenPopup: (request: { scopes: string[] }) => Promise<TokenResult>;
  ssoSilent?: (request: { scopes: string[]; loginHint?: string }) => Promise<TokenResult>;
  loginPopup?: (request: { scopes: string[] }) => Promise<TokenResult>;
  loginRedirect?: (request: { scopes: string[] }) => Promise<void>;
  handleRedirectPromise?: () => Promise<TokenResult | null>;
  logoutPopup?: (request: { account: MsalAccount }) => Promise<void>;
};

type MsalModule = {
  PublicClientApplication: new (config: unknown) => MsalApp;
  createNestablePublicClientApplication?: (config: unknown) => Promise<MsalApp>;
};

type OfficeDialog = {
  addEventHandler: (event: string, handler: (arg: { message?: string; error?: number }) => void) => void;
  close: () => void;
};

type OfficeUi = {
  displayDialogAsync: (
    url: string,
    options: { height: number; width: number; promptBeforeOpen?: boolean },
    callback: (result: { status: string; value?: OfficeDialog; error?: { message?: string } }) => void,
  ) => void;
  messageParent?: (message: string) => void;
};

export type GraphAppKind = "mail" | "sharepoint";

export type AuthCallbackResult =
  | { status: "none" }
  | { status: "popup" }
  | { status: "dialog" }
  | { status: "redirect"; account: string }
  | { status: "error"; message: string };

const DIALOG_KEY = "kapadia.auth.dialog";
const TOKEN_PREFIX = "kapadia.token.";

const apps = new Map<string, Promise<MsalApp>>();
const memoryTokens = new Map<GraphAppKind, { account: string; accessToken: string; expiresOn: number }>();

function clientIdFor(kind: GraphAppKind): string {
  return kind === "mail" ? MAIL_CLIENT_ID : SHAREPOINT_CLIENT_ID;
}

function scopesFor(kind: GraphAppKind, write = false): string[] {
  if (kind === "mail") return MAIL_SCOPES;
  return write ? SHAREPOINT_WRITE_SCOPES : SHAREPOINT_READ_SCOPES;
}

export function authResponsePresent(href: string): boolean {
  return /[?&#](?:code|error|error_description|client_info|state)=/.test(href);
}

export function dialogKindFromHash(hash: string): GraphAppKind | null {
  if (hash.startsWith("#start-auth-sharepoint")) return "sharepoint";
  if (hash.startsWith("#start-auth")) return "mail";
  return null;
}

function officeUi(): OfficeUi | undefined {
  if (typeof window === "undefined") return undefined;
  return (window as unknown as { Office?: { context?: { ui?: OfficeUi } } }).Office?.context?.ui;
}

function nestedAuthSupported(): boolean {
  if (typeof window === "undefined") return false;
  const office = (window as unknown as {
    Office?: { context?: { requirements?: { isSetSupported?: (name: string, version: string) => boolean } } };
  }).Office;
  try {
    return Boolean(office?.context?.requirements?.isSetSupported?.("NestedAppAuth", "1.1"));
  } catch {
    return false;
  }
}

function inPopupOrFrame(): boolean {
  if (typeof window === "undefined") return false;
  try {
    if (window.opener && window.opener !== window) return true;
  } catch {
    return true;
  }
  try {
    return window.parent !== window;
  } catch {
    return true;
  }
}

function rememberToken(kind: GraphAppKind, result: TokenResult): { account: string; accessToken: string } {
  const account = accountName(result);
  const expiresOn = result.expiresOn?.getTime() ?? Date.now() + 45 * 60 * 1000;
  const stored = { account, accessToken: result.accessToken, expiresOn };
  memoryTokens.set(kind, stored);
  if (typeof sessionStorage !== "undefined") {
    sessionStorage.setItem(`${TOKEN_PREFIX}${kind}`, JSON.stringify(stored));
  }
  return { account, accessToken: result.accessToken };
}

function cachedToken(kind: GraphAppKind): { account: string; accessToken: string } | null {
  const memory = memoryTokens.get(kind);
  const raw = memory ?? (typeof sessionStorage !== "undefined" ? safeParse(sessionStorage.getItem(`${TOKEN_PREFIX}${kind}`)) : null);
  if (!raw?.accessToken || raw.expiresOn <= Date.now() + 60_000) return null;
  return { account: raw.account, accessToken: raw.accessToken };
}

function safeParse(value: string | null): { account: string; accessToken: string; expiresOn: number } | null {
  if (!value) return null;
  try {
    return JSON.parse(value) as { account: string; accessToken: string; expiresOn: number };
  } catch {
    return null;
  }
}

async function msalApp(kind: GraphAppKind): Promise<MsalApp> {
  const clientId = clientIdFor(kind);
  const existing = apps.get(clientId);
  if (existing) return existing;
  const created = (async () => {
    const msal = (await import("@azure/msal-browser")) as unknown as MsalModule;
    const config = {
      auth: {
        clientId,
        authority: `https://login.microsoftonline.com/${FIRM_TENANT_ID}`,
        redirectUri: redirectUri(),
      },
      cache: { cacheLocation: "localStorage" },
    };
    if (nestedAuthSupported() && msal.createNestablePublicClientApplication) {
      try {
        return await msal.createNestablePublicClientApplication(config);
      } catch {
        /* Nested App Authentication is unavailable in this host. */
      }
    }
    const app = new msal.PublicClientApplication(config);
    await app.initialize?.();
    return app;
  })();
  apps.set(clientId, created);
  return created;
}

function accountName(result: TokenResult): string {
  return result.account?.username || result.account?.name || "";
}

function assertFirmAccount(username: string): void {
  if (username && isConsumerAccount(username)) {
    throw new Error("Personal Outlook.com accounts are not used. Sign in with tejas@, support@, or attorney@.");
  }
}

function readableAuthError(error: unknown, kind: GraphAppKind): Error {
  const raw = error instanceof Error ? error.message : String(error || "");
  const label = kind === "mail" ? "Email" : "SharePoint";
  if (/user_cancelled|user cancelled|popup_window_error|empty_window/i.test(raw)) {
    return new Error(`${label} sign-in was cancelled or the Microsoft window was closed before it finished.`);
  }
  if (/popup.*block|blocked/i.test(raw)) {
    return new Error(`${label} sign-in could not open a Microsoft window. Allow pop-ups for this site and try again.`);
  }
  if (/redirect|AADSTS50011/i.test(raw)) {
    return new Error(`${label} sign-in failed because the redirect address is not registered. Add ${redirectUri()} to the Entra app.`);
  }
  if (/AADSTS65001|consent_required|AADSTS90094/i.test(raw)) {
    return new Error(`${label} sign-in needs consent for the firm Microsoft 365 permissions.`);
  }
  return new Error(raw || `${label} sign-in failed.`);
}

async function interactivePopup(app: MsalApp, scopes: string[]): Promise<TokenResult> {
  if (app.loginPopup) return app.loginPopup({ scopes });
  return app.acquireTokenPopup({ scopes });
}

async function signInWithDialog(kind: GraphAppKind, write: boolean): Promise<{ account: string; accessToken: string }> {
  const ui = officeUi();
  if (!ui?.displayDialogAsync) {
    throw new Error("Microsoft sign-in could not open a window in this Office pane.");
  }
  const office = (window as unknown as {
    Office?: {
      EventType?: { DialogMessageReceived?: string; DialogEventReceived?: string };
      AsyncResultStatus?: { Succeeded?: string };
    };
  }).Office;
  const messageEvent = office?.EventType?.DialogMessageReceived || "dialogMessageReceived";
  const closeEvent = office?.EventType?.DialogEventReceived || "dialogEventReceived";
  const succeeded = office?.AsyncResultStatus?.Succeeded || "succeeded";
  const hash = kind === "sharepoint" ? "#start-auth-sharepoint" : "#start-auth";
  const writeFlag = write ? "&write=1" : "";
  return new Promise((resolve, reject) => {
    ui.displayDialogAsync(`${redirectUri()}${hash}${writeFlag}`, { height: 60, width: 40, promptBeforeOpen: false }, (result) => {
      if (result.status !== succeeded || !result.value) {
        reject(new Error(result.error?.message || "Microsoft sign-in could not open a window in this Office pane."));
        return;
      }
      const dialog = result.value;
      let settled = false;
      dialog.addEventHandler(messageEvent, (event) => {
        if (settled) return;
        settled = true;
        dialog.close();
        if (!event.message) {
          reject(new Error("Microsoft sign-in did not return an account."));
          return;
        }
        try {
          const payload = JSON.parse(event.message) as { account?: string; accessToken?: string; expiresOn?: number; error?: string };
          if (payload.error) {
            reject(new Error(payload.error));
            return;
          }
          if (!payload.accessToken) {
            reject(new Error("Microsoft sign-in did not return a token. Confirm the redirect URI in Entra ID."));
            return;
          }
          resolve(rememberToken(kind, {
            accessToken: payload.accessToken,
            account: { username: payload.account },
            expiresOn: payload.expiresOn ? new Date(payload.expiresOn) : null,
          }));
        } catch {
          reject(new Error("Microsoft sign-in returned an unreadable response."));
        }
      });
      dialog.addEventHandler(closeEvent, () => {
        if (settled) return;
        settled = true;
        reject(new Error("Microsoft sign-in was closed before it finished."));
      });
    });
  });
}

async function postDialogResult(payload: Record<string, unknown>): Promise<void> {
  const started = Date.now();
  while (Date.now() - started < 4000) {
    const ui = officeUi();
    if (ui?.messageParent) {
      ui.messageParent(JSON.stringify(payload));
      return;
    }
    await new Promise((resolve) => setTimeout(resolve, 100));
  }
  throw new Error("Microsoft sign-in finished, but the Office pane did not receive the result.");
}

export async function completeAuthCallback(): Promise<AuthCallbackResult> {
  if (typeof window === "undefined") return { status: "none" };

  const startKind = dialogKindFromHash(window.location.hash);
  if (startKind) {
    const write = /(?:\?|&)write=1(?:&|$)/.test(window.location.hash) || window.location.search.includes("write=1");
    sessionStorage.setItem(DIALOG_KEY, JSON.stringify({ kind: startKind, write }));
    try {
      const app = await msalApp(startKind);
      if (!app.loginRedirect) throw new Error("Microsoft sign-in redirect is unavailable.");
      await app.loginRedirect({ scopes: scopesFor(startKind, write) });
      return { status: "dialog" };
    } catch (error) {
      const message = readableAuthError(error, startKind).message;
      try {
        await postDialogResult({ error: message });
      } catch {
        /* The dialog can still show the error if the parent is gone. */
      }
      return { status: "error", message };
    }
  }

  if (!authResponsePresent(window.location.href)) {
    await resumeCachedRedirect();
    return { status: "none" };
  }

  if (inPopupOrFrame() && !sessionStorage.getItem(DIALOG_KEY)) {
    try {
      const bridge = await import("@azure/msal-browser/redirect-bridge");
      await bridge.broadcastResponseToMainFrame();
      return { status: "popup" };
    } catch (error) {
      const raw = error instanceof Error ? error.message : "";
      const message = /invalid_state|no_token_request_cache_error/i.test(raw)
        ? "Microsoft sign-in could not be matched to this window. Close it and click Sign in again."
        : raw || "Microsoft sign-in could not return to the add-in.";
      return { status: "error", message };
    }
  }

  const dialog = safeParseDialog(sessionStorage.getItem(DIALOG_KEY));
  if (dialog) {
    try {
      const app = await msalApp(dialog.kind);
      const result = await app.handleRedirectPromise?.();
      sessionStorage.removeItem(DIALOG_KEY);
      if (!result?.accessToken) {
        throw new Error("Microsoft sign-in did not return a token.");
      }
      const stored = rememberToken(dialog.kind, result);
      assertFirmAccount(stored.account);
      await postDialogResult({
        account: stored.account,
        accessToken: stored.accessToken,
        expiresOn: result.expiresOn?.getTime() ?? Date.now() + 45 * 60 * 1000,
      });
      return { status: "dialog" };
    } catch (error) {
      const message = readableAuthError(error, dialog.kind).message;
      sessionStorage.removeItem(DIALOG_KEY);
      try {
        await postDialogResult({ error: message });
      } catch {
        /* Show the error in the dialog if the parent cannot be reached. */
      }
      return { status: "error", message };
    }
  }

  try {
    const account = await resumeCachedRedirect();
    if (account) return { status: "redirect", account };
    return { status: "error", message: "Microsoft returned a sign-in response, but the add-in could not finish signing in." };
  } catch (error) {
    return { status: "error", message: error instanceof Error ? error.message : "Microsoft sign-in failed." };
  }
}

function safeParseDialog(value: string | null): { kind: GraphAppKind; write: boolean } | null {
  if (!value) return null;
  try {
    const parsed = JSON.parse(value) as { kind?: string; write?: boolean };
    if (parsed.kind === "mail" || parsed.kind === "sharepoint") return { kind: parsed.kind, write: Boolean(parsed.write) };
  } catch {
    return null;
  }
  return null;
}

async function resumeCachedRedirect(): Promise<string | null> {
  for (const kind of ["mail", "sharepoint"] as GraphAppKind[]) {
    try {
      const app = await msalApp(kind);
      const result = await app.handleRedirectPromise?.();
      if (result?.accessToken) {
        const stored = rememberToken(kind, result);
        assertFirmAccount(stored.account);
        return stored.account;
      }
    } catch {
      /* The other app registration may own this response. */
    }
  }
  return null;
}

/** Restore a previous sign-in without opening a Microsoft window. */
export async function restoreSession(kind: GraphAppKind, write = false): Promise<{ account: string; accessToken: string } | null> {
  const cached = cachedToken(kind);
  if (cached) {
    try {
      assertFirmAccount(cached.account);
      return cached;
    } catch {
      return null;
    }
  }
  try {
    const app = await msalApp(kind);
    const existing = app.getAllAccounts()[0];
    const scopes = scopesFor(kind, write);
    if (existing) {
      const silent = await app.acquireTokenSilent({ scopes, account: existing });
      const account = accountName(silent) || existing.username || "";
      assertFirmAccount(account);
      return rememberToken(kind, silent);
    }
    if (app.ssoSilent) {
      const sso = await app.ssoSilent({ scopes });
      assertFirmAccount(accountName(sso));
      return rememberToken(kind, sso);
    }
  } catch {
    return null;
  }
  return null;
}

export async function currentAccount(kind: GraphAppKind = "mail"): Promise<string | null> {
  const cached = cachedToken(kind);
  if (cached?.account) return cached.account;
  try {
    const app = await msalApp(kind);
    return app.getAllAccounts()[0]?.username ?? null;
  } catch {
    return null;
  }
}

export async function signIn(kind: GraphAppKind, write = false): Promise<{ account: string; accessToken: string }> {
  const cached = cachedToken(kind);
  if (cached) {
    assertFirmAccount(cached.account);
    return cached;
  }
  const app = await msalApp(kind);
  const scopes = scopesFor(kind, write);
  const existing = app.getAllAccounts()[0];
  if (existing) {
    try {
      const silent = await app.acquireTokenSilent({ scopes, account: existing });
      assertFirmAccount(accountName(silent) || existing.username || "");
      return rememberToken(kind, silent);
    } catch {
      /* Interactive sign-in is still required. */
    }
  }
  if (app.ssoSilent) {
    try {
      const sso = await app.ssoSilent({ scopes });
      assertFirmAccount(accountName(sso));
      return rememberToken(kind, sso);
    } catch {
      /* A Microsoft session is not available yet. */
    }
  }
  try {
    const interactive = await interactivePopup(app, scopes);
    const account = accountName(interactive);
    assertFirmAccount(account);
    return rememberToken(kind, interactive);
  } catch (error) {
    if (officeUi()?.displayDialogAsync) {
      try {
        return await signInWithDialog(kind, write);
      } catch (dialogError) {
        throw readableAuthError(dialogError, kind);
      }
    }
    throw readableAuthError(error, kind);
  }
}

export async function getAccessToken(kind: GraphAppKind, write = false): Promise<string> {
  const cached = cachedToken(kind);
  if (cached) {
    assertFirmAccount(cached.account);
    return cached.accessToken;
  }
  const app = await msalApp(kind);
  const scopes = scopesFor(kind, write);
  const account = app.getAllAccounts()[0];
  if (!account) {
    const signed = await signIn(kind, write);
    return signed.accessToken;
  }
  try {
    const silent = await app.acquireTokenSilent({ scopes, account });
    assertFirmAccount(account.username || "");
    return rememberToken(kind, silent).accessToken;
  } catch {
    const interactive = await signIn(kind, write);
    return interactive.accessToken;
  }
}

export async function signOut(): Promise<void> {
  for (const kind of ["mail", "sharepoint"] as GraphAppKind[]) {
    try {
      const app = await msalApp(kind);
      const account = app.getAllAccounts()[0];
      if (account && app.logoutPopup) await app.logoutPopup({ account });
    } catch {
      /* Local sign-out still stands. */
    }
  }
  apps.clear();
  memoryTokens.clear();
  if (typeof sessionStorage !== "undefined") {
    for (const key of Object.keys(sessionStorage)) {
      if (key.startsWith("msal.") || key.startsWith(TOKEN_PREFIX) || key === DIALOG_KEY) sessionStorage.removeItem(key);
    }
  }
  if (typeof localStorage !== "undefined") {
    for (const key of Object.keys(localStorage)) {
      if (key.startsWith("msal.") || key.startsWith(TOKEN_PREFIX)) localStorage.removeItem(key);
    }
  }
}

export function graphAuthConfigured(): boolean {
  return Boolean(MAIL_CLIENT_ID && SHAREPOINT_CLIENT_ID && FIRM_TENANT_ID);
}
