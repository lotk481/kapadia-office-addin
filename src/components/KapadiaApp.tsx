"use client";

import { useEffect, useMemo, useRef, useState } from "react";
import { SAMPLE_EMAILS, SAMPLE_MATTERS, SAMPLE_OPPOSING_REDLINE, SAMPLE_OUR_RIDER, SAMPLE_WORD_DOCS, SEED_CLAUSES } from "@/lib/sampleData";
import { detectMatter } from "@/lib/matterDetect";
import { compressedSize, findDuplicateNames, oversizedPdfs, suggestFolder } from "@/lib/filing";
import { formatBytes, scanCompose } from "@/lib/guardrails";
import { TEMPLATE_IDS, TEMPLATE_LABELS, buildTemplate, type TemplateId } from "@/lib/templates";
import { MAILBOXES, mailboxFromEmail, signatureHtml } from "@/lib/signatures";
import { fillPlaceholders, remainingBlanks, stripHighlights } from "@/lib/placeholders";
import { compareRiders, comparisonTableHtml } from "@/lib/redline";
import { extractDocxText } from "@/lib/docxText";
import {
  detectHost,
  insertOutlookHtml,
  insertWordHtml,
  readOutlookItem,
  watchOutlookItemChanged,
  readWordText,
  replaceWordPlaceholders,
  setWordWatermark,
  stripWordHighlights,
  type HostMode,
} from "@/lib/officeHost";
import type { Clause, MailboxId, Matter, SampleAttachment, SampleEmail, SharePointFolder } from "@/lib/types";
import { SHAREPOINT_FOLDERS } from "@/lib/types";
import { CopyButton, Pill, Toggle } from "@/components/ui";
import { sanitizeHtml, textToHtml } from "@/lib/sanitizeHtml";
import { WordOutlookTools, insertIntoWordOrPreview } from "@/components/WordOutlookTools";
import { OutlookSharePointAttach } from "@/components/SharePointAttach";
import { currentAccount, restoreSession, signIn, signOut } from "@/lib/msalAuth";
import { WordMatterFlow } from "@/components/WordMatterFlow";
import { FolderAssistantPanel } from "@/components/FolderAssistantPanel";
import { liveSharePointMatters, matterNumberFromPath } from "@/lib/folderMatter";
import { currentDocumentUrl } from "@/lib/graphFolder";
import { readWordMatterStamp } from "@/lib/officeHost";
import { loadSharePointMatters, searchMatterEmails, uploadMatterFile } from "@/lib/graphLive";
import { BASE_PATH } from "@/lib/firmConfig";
import { WORD_TEMPLATES_ENABLED } from "@/lib/featureFlags";
import { graphConnectionNotice } from "@/lib/graphNotice";
import { clearedMatterStaysCleared, detectEmailMatter, manualMatterForEmail, rememberRecentMatter, saveManualMatter } from "@/lib/matterSearch";
import { MatterSearch } from "@/components/MatterSearch";
import { isDarkBackground } from "@/lib/folderNav";

type Workspace = "outlook" | "word" | "deploy" | "settings";
type OutlookTool = "matter" | "file" | "template" | "guard" | "assistant";
type WordTool = "clauses" | "fields" | "finalize" | "redline" | OutlookTool;

function readLaunchParams(): { preview: string | null; tool: string | null } {
  if (typeof window === "undefined") return { preview: null, tool: null };
  const params = new URLSearchParams(window.location.search);
  return { preview: params.get("preview"), tool: params.get("tool") };
}

function isOutlookTool(value: string | null): value is OutlookTool {
  return value === "matter" || value === "file" || value === "template" || value === "guard" || value === "assistant";
}

const EMPTY_LIVE_MATTER: Matter = {
  number: "",
  title: "No live matter selected",
  practice: "real-estate",
  side: "buyer",
  status: "No live matter selected",
  site: "RealEstateFiles",
  folderName: "",
  sharePointUrl: "",
  practicePantherUrl: "",
  practicePantherId: "",
  dates: {},
  contacts: [],
  fields: {
    clientNames: "",
    propertyAddress: "",
    block: "N/A",
    lot: "N/A",
    purchasePrice: "N/A",
    deposit: "N/A",
    closingDate: "N/A",
    opposingCounsel: "N/A",
    titleCompany: "N/A",
    municipality: "N/A",
    county: "N/A",
  },
  events: [],
  existingFiles: {},
  source: "sharepoint",
};

const EMPTY_LIVE_EMAIL: SampleEmail = {
  id: "live-empty",
  folder: "inbox",
  from: "",
  to: [],
  cc: [],
  subject: "No live email loaded",
  received: "",
  bodyText: "",
  bodyHtml: "",
  attachments: [],
  live: true,
};

export function KapadiaApp() {
  const [host, setHost] = useState<HostMode>("browser");
  const [hostReady, setHostReady] = useState(false);
  const [workspace, setWorkspace] = useState<Workspace>("outlook");
  const [outlookTool, setOutlookTool] = useState<OutlookTool>("matter");
  const [wordTool, setWordTool] = useState<WordTool>("matter");
  const [mailbox, setMailbox] = useState<MailboxId>("tejas");
  const [emailId, setEmailId] = useState(SAMPLE_EMAILS[0].id);
  const [emails, setEmails] = useState<SampleEmail[]>(SAMPLE_EMAILS);
  const [docKey, setDocKey] = useState<keyof typeof SAMPLE_WORD_DOCS>("buyer-rider");
  const [docHtml, setDocHtml] = useState(SAMPLE_WORD_DOCS["buyer-rider"].html);
  const [matterNumber, setMatterNumber] = useState("");
  const [emailKey, setEmailKey] = useState("");
  const [detectReason, setDetectReason] = useState("");
  const clearedEmailKeyRef = useRef("");
  const [focusMatterSearch, setFocusMatterSearch] = useState(false);
  const mattersRef = useRef<Matter[]>([]);
  const [clauses, setClauses] = useState<Clause[]>(SEED_CLAUSES);
  const [status, setStatus] = useState("");
  const [authError, setAuthError] = useState("");
  const [sharePointPending, setSharePointPending] = useState(false);
  const [watermark, setWatermark] = useState(true);
  const [panePreview, setPanePreview] = useState(false);
  const [matters, setMatters] = useState<Matter[]>(SAMPLE_MATTERS);
  const [ppStatus, setPpStatus] = useState("PracticePanther: sample data");
  const [ppConnected, setPpConnected] = useState(false);
  const [previewHost, setPreviewHost] = useState<HostMode | null>(null);
  const [graphAccount, setGraphAccount] = useState<string | null>(null);
  const [liveMatters, setLiveMatters] = useState(false);
  const [liveMail, setLiveMail] = useState(false);
  const docRef = useRef<HTMLDivElement>(null);

  const liveMode = liveMail || liveMatters;
  const shownMatters = liveMode ? liveSharePointMatters(matters) : matters;
  const shownEmails = liveMode ? emails.filter((item) => item.live) : emails;
  const email = shownEmails.find((e) => e.id === emailId) ?? shownEmails[0] ?? (liveMode ? EMPTY_LIVE_EMAIL : SAMPLE_EMAILS[0]);
  mattersRef.current = shownMatters;
  const matter = shownMatters.find((m) => m.number === matterNumber) ?? EMPTY_LIVE_MATTER;
  const demo = host === "browser";
  const sampleMode = !liveMode;
  const asset = (path: string) => `${BASE_PATH}${path}`;

  useEffect(() => {
    const applyTheme = () => {
      const theme = window.Office?.context?.officeTheme;
      const dark = Boolean(theme && (theme.isDarkTheme || isDarkBackground(theme.bodyBackgroundColor)));
      document.documentElement.dataset.theme = dark ? "dark" : "light";
    };
    applyTheme();
    const timer = window.setInterval(applyTheme, 2000);
    return () => window.clearInterval(timer);
  }, []);

  useEffect(() => {
    const launch = readLaunchParams();
    detectHost().then(async (mode) => {
      setHostReady(true);
      const preview = launch.preview === "word" || launch.preview === "outlook" ? launch.preview : null;
      const effective = preview ?? mode;
      if (preview) setPreviewHost(preview);
      setHost(effective);
      setHostReady(true);
      if (isOutlookTool(launch.tool)) {
        setOutlookTool(launch.tool);
        if (effective === "word" || preview === "word") {
          setWorkspace("word");
          setWordTool(launch.tool === "template" && !WORD_TEMPLATES_ENABLED ? "clauses" : launch.tool);
        }
      }
      if (effective === "outlook") {
        setWorkspace("outlook");
        const item = await readOutlookItem();
        if (item) {
          const live: SampleEmail = {
            id: "live-outlook",
            folder: item.isCompose ? "compose" : "inbox",
            from: item.from || MAILBOXES.tejas.email,
            to: item.to,
            cc: item.cc,
            subject: item.subject,
            received: "Open item",
            bodyText: item.bodyText,
            bodyHtml: sanitizeHtml(item.bodyHtml || textToHtml(item.bodyText)),
            attachments: item.attachments.map((a, i) => ({
              id: `live-${i}`,
              name: a.name,
              sizeBytes: a.sizeBytes,
              contentType: "application/octet-stream",
            })),
            live: true,
          };
          setEmails([live]);
          setEmailId(live.id);
          setMailbox(mailboxFromEmail(item.from || MAILBOXES.tejas.email));
          applyEmailMatter(live, item.conversationId || item.itemId || live.subject);
          watchOutlookItemChanged(() => void refreshOutlookItem());
        }
      }
      if (effective === "word") {
        setWorkspace("word");
        if (!isOutlookTool(launch.tool)) setWordTool("matter");
        const text = await readWordText();
        if (text) {
          setDocHtml(textToHtml(text));
          const fromPath = matterNumberFromPath(currentDocumentUrl());
          const stamped = await readWordMatterStamp();
          if (fromPath) {
            setMatterNumber(fromPath);
            setDetectReason(`Matter ${fromPath} is in the document folder path.`);
          } else if (stamped) {
            setMatterNumber(stamped);
            setDetectReason(`Matter ${stamped} is stamped on this document.`);
          } else {
            const found = detectMatter(text, mattersRef.current);
            if (found) {
              setMatterNumber(found.number);
              setDetectReason(`Matter ${found.number} was found in the document text.`);
            } else {
              setMatterNumber("");
              setDetectReason("");
            }
          }
        }
      }
    }).catch(() => setHostReady(true));
    void (async () => {
      const mail = await restoreSession("mail");
      if (!mail) {
        const account = await currentAccount("mail");
        if (account) setGraphAccount(account);
        return;
      }
      setGraphAccount(mail.account);
      setLiveMail(true);
      setMatters([]);
      setEmails((prev) => prev.filter((item) => item.live));
      const sharePoint = await restoreSession("sharepoint", true);
      if (!sharePoint) return;
      try {
        const live = liveSharePointMatters(await loadSharePointMatters());
        if (live.length) {
          setMatters(live);
          setLiveMatters(true);
          const fromPath = matterNumberFromPath(currentDocumentUrl());
          if (fromPath && live.some((item) => item.number === fromPath)) setMatterNumber(fromPath);
        }
      } catch {
        /* Live lists can wait for the next open if SharePoint is briefly unavailable. */
      }
    })();
    fetch("/api/clauses")
      .then((r) => r.json())
      .then((j) => {
        if (Array.isArray(j.clauses) && j.clauses.length) setClauses(j.clauses);
      })
      .catch(() => undefined);
    fetch("/api/practicepanther/status")
      .then((r) => r.json())
      .then((j) => {
        setPpConnected(Boolean(j.connected));
        setPpStatus(j.connected ? "PracticePanther: connected" : "PracticePanther: sample data");
      })
      .catch(() => setPpStatus("PracticePanther: sample data"));
    fetch("/api/practicepanther/matters")
      .then((r) => r.json())
      .then((j) => {
        if (j.mode === "sample") return;
        if (Array.isArray(j.matters) && j.matters.length) setMatters(j.matters);
      })
      .catch(() => undefined);
  }, []);

  useEffect(() => {
    const safe = sanitizeHtml(docHtml);
    if (docRef.current && docRef.current.innerHTML !== safe) {
      docRef.current.innerHTML = safe;
    }
  }, [docHtml, workspace, docKey]);

  const detected = useMemo(
    () => detectEmailMatter(email, shownMatters)?.matter,
    [email, shownMatters],
  );

  useEffect(() => {
    if (host !== "outlook" || workspace !== "outlook") return;
    applyEmailMatter(email, emailKey || email.id);
    // Re-detect when the open email or the live matter list changes.
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [host, workspace, email.id, shownMatters]);

  async function finishSharePoint() {
    await signIn("sharepoint");
    const live = liveSharePointMatters(await loadSharePointMatters());
    setMatters(live);
    setLiveMatters(true);
    const fromPath = matterNumberFromPath(currentDocumentUrl());
    if (fromPath && live.some((item) => item.number === fromPath)) setMatterNumber(fromPath);
    else if (live.length) setMatterNumber(live[0].number);
    setSharePointPending(false);
  }

  async function connectMicrosoft() {
    setAuthError("");
    setSharePointPending(false);
    try {
      const mail = await signIn("mail");
      setGraphAccount(mail.account);
      setLiveMail(true);
      setMatters([]);
      setEmails((prev) => prev.filter((item) => item.live));
      try {
        await finishSharePoint();
      } catch (error) {
        const message = error instanceof Error ? error.message : "SharePoint sign-in did not finish.";
        setSharePointPending(true);
        setAuthError(`${message} Email is signed in. Use Continue SharePoint sign-in to load live matters.`);
      }
      try {
        const related = await searchMatterEmails(matterNumber, MAILBOXES[mailbox].email);
        if (related.length) {
          setEmails(related);
          setEmailId(related[0].id);
        }
      } catch {
        /* Mail search can wait until a matter is selected. */
      }
      setStatus(`Signed in as ${mail.account}. Emails are read without changing read/unread state.`);
    } catch (error) {
      setLiveMail(false);
      setLiveMatters(false);
      const message = error instanceof Error ? error.message : "Microsoft 365 sign-in failed. Sample data remains labeled as sample.";
      setAuthError(message);
      setStatus(message);
    }
  }

  async function continueSharePoint() {
    setAuthError("");
    try {
      await finishSharePoint();
      setStatus("SharePoint matters are loaded from the firm lists.");
    } catch (error) {
      const message = error instanceof Error ? error.message : "SharePoint sign-in did not finish.";
      setSharePointPending(true);
      setAuthError(message);
    }
  }

  function applyEmailMatter(item: SampleEmail, key: string) {
    setEmailKey(key);
    const manual = manualMatterForEmail(key);
    if (manual && mattersRef.current.some((entry) => entry.number === manual)) {
      setMatterNumber(manual);
      setDetectReason(workspace === "word" ? "Manually chosen for this document." : "Manually chosen for this email.");
      return;
    }
    if (clearedMatterStaysCleared(clearedEmailKeyRef.current, key)) {
      setMatterNumber("");
      setDetectReason("");
      return;
    }
    const hit = detectEmailMatter(item, mattersRef.current, graphAccount || "");
    if (hit) {
      setMatterNumber(hit.matter.number);
      setDetectReason(hit.reason);
      rememberRecentMatter(hit.matter.number);
      return;
    }
    setMatterNumber("");
    setDetectReason("");
  }

  async function refreshOutlookItem() {
    const item = await readOutlookItem();
    if (!item) return;
    const live: SampleEmail = {
      id: item.itemId || "live-outlook",
      folder: item.isCompose ? "compose" : "inbox",
      from: item.from || MAILBOXES.tejas.email,
      to: item.to,
      cc: item.cc,
      subject: item.subject,
      received: "Open item",
      bodyText: item.bodyText,
      bodyHtml: sanitizeHtml(item.bodyHtml || textToHtml(item.bodyText)),
      attachments: item.attachments.map((attachment, index) => ({
        id: `live-${index}`,
        name: attachment.name,
        sizeBytes: attachment.sizeBytes,
        contentType: "application/octet-stream",
      })),
      live: true,
    };
    setEmails([live]);
    setEmailId(live.id);
    applyEmailMatter(live, item.conversationId || item.itemId || live.subject);
  }

  function chooseMatter(number: string) {
    clearedEmailKeyRef.current = "";
    setFocusMatterSearch(false);
    setMatterNumber(number);
    setDetectReason(workspace === "word" ? "Manually chosen for this document." : "Manually chosen for this email.");
    saveManualMatter(emailKey || email.id, number);
    rememberRecentMatter(number);
  }

  function clearMatter() {
    const key = emailKey || email.id;
    clearedEmailKeyRef.current = key;
    setMatterNumber("");
    setDetectReason("");
    setFocusMatterSearch(true);
    saveManualMatter(key, null);
  }

  function useDetectedMatter() {
    clearedEmailKeyRef.current = "";
    setFocusMatterSearch(false);
    applyEmailMatter(email, emailKey || email.id);
  }

  async function hydrateMatter(number: string) {
    chooseMatter(number);
    if (liveMatters) return;
    try {
      const res = await fetch(`/api/practicepanther/matters?id=${encodeURIComponent(number)}`);
      const json = await res.json();
      if (json.matter) {
        setMatters((prev) => {
          const rest = prev.filter((m) => m.number !== json.matter.number && m.practicePantherId !== json.matter.practicePantherId);
          return [json.matter, ...rest];
        });
      }
    } catch {
      // Keep the list row if the detail lookup fails.
    }
  }

  function syncDocFromEditor() {
    if (docRef.current) setDocHtml(sanitizeHtml(docRef.current.innerHTML));
  }

  function insertHtmlAtCursor(html: string) {
    const el = docRef.current;
    if (!el) {
      setDocHtml((prev) => sanitizeHtml(`${prev}${html}`));
      return;
    }
    el.focus();
    const sel = window.getSelection();
    if (sel && sel.rangeCount && el.contains(sel.anchorNode)) {
      const range = sel.getRangeAt(0);
      range.deleteContents();
      const temp = document.createElement("div");
      temp.innerHTML = sanitizeHtml(html);
      const frag = document.createDocumentFragment();
      while (temp.firstChild) frag.appendChild(temp.firstChild);
      range.insertNode(frag);
    } else {
      el.innerHTML += sanitizeHtml(html);
    }
    setDocHtml(sanitizeHtml(el.innerHTML));
  }

  if (!hostReady) {
    return (
      <div className="app" data-testid="app-root">
        <p className="muted">Opening Kapadia Law…</p>
      </div>
    );
  }

  return (
    <div className="app" data-testid="app-root">
      <header className="topbar">
        <div className="brand">
          <div className="mark">
            {/* Static GitHub Pages export cannot use the Next.js image optimizer. */}
            {/* eslint-disable-next-line @next/next/no-img-element */}
            <img src={asset("/branding/scales-gold.svg")} alt="Kapadia Law scales of justice" />
          </div>
          <div>
            <div className="kicker">Law Offices of</div>
            <h1>Tejas S. Kapadia, PC</h1>
          </div>
        </div>
        <div className="header-actions">
          <span className={`status-dot ${liveMatters || liveMail ? "live" : ""}`} data-testid="graph-badge" title={liveMatters || liveMail ? `Live Microsoft 365${graphAccount ? `: ${graphAccount}` : ""}` : "Sample data"} />
          <span className="status-label" data-testid="host-badge">{liveMatters || liveMail ? "Live" : "Sample"}</span>
          <span className="status-label" data-testid="pp-badge" title={ppStatus}>{ppConnected ? "PP live" : "PP sample"}</span>
          {!(liveMatters || liveMail) && (
            <button className="header-signin" data-testid="header-signin" onClick={() => void connectMicrosoft()}>Sign in</button>
          )}
          <details className="more-menu">
            <summary aria-label="More">More</summary>
            <div className="menu">
              {(host === "browser" || previewHost) && (
                <>
                  <button data-testid="mode-outlook" onClick={() => setWorkspace("outlook")}>Outlook preview</button>
                  <button data-testid="mode-word" onClick={() => setWorkspace("word")}>Word preview</button>
                </>
              )}
              <button data-testid="mode-settings" onClick={() => setWorkspace("settings")}>Connection</button>
              <button data-testid="mode-deploy" onClick={() => setWorkspace("deploy")}>Deploy</button>
            </div>
          </details>
        </div>
      </header>
      {sampleMode && (
        <div className="banner sample" data-testid="demo-banner">
          Sample data — not a live client file.
        </div>
      )}
      {authError && (
        <div className="banner error" data-testid="auth-error" role="alert">
          {authError}
          {sharePointPending && (
            <button className="header-signin" data-testid="sharepoint-signin" onClick={() => void continueSharePoint()}>
              Continue SharePoint sign-in
            </button>
          )}
        </div>
      )}
      {demo && (workspace === "outlook" || workspace === "word") && (
        <nav className="nav">
          <Toggle
            checked={panePreview}
            onChange={setPanePreview}
            label="Task pane width"
            testId="pane-width-toggle"
          />
        </nav>
      )}

      {workspace === "outlook" && (
        <div className={`shell ${panePreview ? "pane-preview" : ""}`}>
          {host !== "outlook" && (
          <section className="panel">
            <div className="panel-h">
              <h2>Mailbox</h2>
              <select data-testid="mailbox-select" value={mailbox} onChange={(e) => setMailbox(e.target.value as MailboxId)}>
                {Object.entries(MAILBOXES).map(([id, m]) => (
                  <option key={id} value={id}>{m.email}</option>
                ))}
              </select>
            </div>
            <div>
              {shownEmails.map((item) => (
                <button
                  key={item.id}
                  className={`mail-item ${item.id === email.id ? "active" : ""}`}
                  data-testid={`email-${item.id}`}
                  onClick={() => {
                    setEmailId(item.id);
                    applyEmailMatter(item, item.id);
                  }}
                >
                  <div className="subject">{item.subject}</div>
                  <small>{item.from} · {item.received}</small>
                </button>
              ))}
            </div>
            <div className="panel-b">
              <p className="muted">To: {email.to.join(", ") || "—"} {email.cc.length ? `· CC: ${email.cc.join(", ")}` : ""}</p>
              <div className="preview-html" dangerouslySetInnerHTML={{ __html: sanitizeHtml(email.bodyHtml) }} />
              <div className="stack" style={{ marginTop: 10 }}>
                {email.attachments.map((a) => (
                  <div key={a.id} className="muted">{a.name} · {formatBytes(a.sizeBytes)}</div>
                ))}
              </div>
              {email.folder === "compose" && (
                <div className="stack" style={{ marginTop: 12 }}>
                  <label className="field">Compose subject
                    <input
                      data-testid="compose-subject"
                      type="text"
                      value={email.subject}
                      onChange={(e) => setEmails((prev) => prev.map((m) => m.id === email.id ? { ...m, subject: e.target.value } : m))}
                    />
                  </label>
                  <label className="field">Compose body
                    <textarea
                      data-testid="compose-body"
                      value={email.bodyText}
                      onChange={(e) => setEmails((prev) => prev.map((m) => m.id === email.id ? { ...m, bodyText: e.target.value, bodyHtml: textToHtml(e.target.value) } : m))}
                    />
                  </label>
                </div>
              )}
            </div>
          </section>
          )}
          {host === "outlook" && (
            <p className="current-mail" data-testid="current-mail">{email.subject}</p>
          )}
          <section className="panel">
            <div className="panel-h"><h2>Kapadia Law</h2></div>
            <div className="panel-b">
              <MatterSearch
                matters={shownMatters}
                selectedNumber={matter.number}
                reason={detectReason}
                onPick={chooseMatter}
                onClear={clearMatter}
                detectedNumber={detectEmailMatter(email, shownMatters, graphAccount || "")?.matter.number}
                onUseDetected={useDetectedMatter}
                focusSearch={focusMatterSearch}
              />
              <div className="toolnav">
                <button className={outlookTool === "matter" ? "active" : ""} data-testid="tool-matter" onClick={() => setOutlookTool("matter")}>Matter</button>
                <button className={outlookTool === "file" ? "active" : ""} data-testid="tool-file" onClick={() => setOutlookTool("file")}>Save and Attach</button>
                <button className={outlookTool === "template" ? "active" : ""} data-testid="tool-template" onClick={() => setOutlookTool("template")}>Templates</button>
                <button className={outlookTool === "guard" ? "active" : ""} data-testid="tool-guard" onClick={() => { setOutlookTool("guard"); setEmailId("mail-compose-guard"); }}>Check Draft</button>
                <button className={outlookTool === "assistant" ? "active" : ""} data-testid="tool-assistant" onClick={() => setOutlookTool("assistant")}>Assistant</button>
              </div>
              {outlookTool === "matter" && <MatterPanel detected={detectReason.startsWith("Manually") || !matter.number ? undefined : matter} matter={matter} matters={shownMatters} onPick={(n) => chooseMatter(n)} />}
              {outlookTool === "file" && <FilePanel email={email} matter={detected ?? matter} mailbox={mailbox} liveMail={liveMail} liveFiles={liveMode} onStatus={setStatus} />}
              {outlookTool === "template" && <TemplatePanel matter={detected ?? matter} mailbox={mailbox} host={host} onInsert={async (html, subject) => {
                const safeHtml = sanitizeHtml(html);
                if (host === "word") {
                  await insertWordHtml(safeHtml);
                  setDocHtml((prev) => sanitizeHtml(`${prev}${safeHtml}`));
                  setStatus("Template inserted into the Word document.");
                  return;
                }
                const ok = host === "outlook" ? await insertOutlookHtml(safeHtml) : false;
                setEmails((prev) => prev.map((m) => m.id === "mail-compose-guard" ? { ...m, subject, bodyHtml: safeHtml, bodyText: safeHtml.replace(/<[^>]+>/g, " "), folder: "compose", cc: [], attachments: [] } : m));
                setEmailId("mail-compose-guard");
                setStatus(ok ? "Template inserted into the Outlook draft." : "Template placed in the demo compose draft.");
              }} />}
              {outlookTool === "guard" && <GuardPanel email={email} onLoadProblemDraft={() => {
                setEmails((prev) => prev.map((m) => m.id === "mail-compose-guard" ? SAMPLE_EMAILS.find((s) => s.id === "mail-compose-guard")! : m));
                setEmailId("mail-compose-guard");
              }} />}
              {outlookTool === "assistant" && <FolderAssistantPanel matters={shownMatters} liveFiles={liveMatters} onSignIn={() => void (liveMail ? continueSharePoint() : connectMicrosoft())} onStatus={setStatus} />}
              {status && <p className="muted" data-testid="status-line">{status}</p>}
            </div>
          </section>
        </div>
      )}

      {workspace === "word" && (
        <div className={`shell ${panePreview || host === "word" ? "pane-preview" : ""} ${host === "word" ? "word-host" : ""}`}>
          {host !== "word" && (
          <section className="panel">
            <div className="panel-h">
              <h2>Document</h2>
              {(demo || previewHost) && (
              <select
                data-testid="word-doc-select"
                value={docKey}
                onChange={(e) => {
                  const key = e.target.value as keyof typeof SAMPLE_WORD_DOCS;
                  setDocKey(key);
                  setDocHtml(sanitizeHtml(SAMPLE_WORD_DOCS[key].html));
                  setMatterNumber(SAMPLE_WORD_DOCS[key].matterNumber);
                }}
              >
                {Object.entries(SAMPLE_WORD_DOCS).map(([key, doc]) => (
                  <option key={key} value={key}>{doc.title}</option>
                ))}
              </select>
              )}
            </div>
            <div className="panel-b" style={{ position: "relative" }}>
              {watermark && <div className="watermark" data-testid="draft-watermark">DRAFT</div>}
              <div
                ref={docRef}
                className="doc"
                data-testid="word-document"
                contentEditable
                suppressContentEditableWarning
                onInput={syncDocFromEditor}
                onPaste={(e) => {
                  e.preventDefault();
                  const html = e.clipboardData.getData("text/html");
                  const text = e.clipboardData.getData("text/plain");
                  insertHtmlAtCursor(html ? sanitizeHtml(html) : textToHtml(text));
                }}
              />
            </div>
          </section>
          )}
          <section className="panel">
            <div className="panel-h"><h2>Kapadia Law</h2></div>
            <div className="panel-b">
              <WordMatterFlow
                matter={matter}
                matters={shownMatters}
                emails={emails}
                mailbox={mailbox}
                host={host}
                docHtml={docHtml}
                docText={docRef.current?.innerText || docHtml.replace(/<[^>]+>/g, "\n")}
                liveMail={liveMail}
                liveFiles={liveMode}
                sharePointReady={liveMatters}
                onSignIn={() => void (liveMail ? continueSharePoint() : connectMicrosoft())}
                onPickMatter={(number) => chooseMatter(number)}
                onClearMatter={clearMatter}
                detectReason={detectReason}
                onStatus={setStatus}
              />
              <details className="drafting-tools">
                <summary>Drafting tools</summary>
              <div className="tool-group">
                <button className={wordTool === "clauses" ? "active" : ""} data-testid="tool-clauses" onClick={() => setWordTool("clauses")}>Clauses</button>
                <button className={wordTool === "fields" ? "active" : ""} data-testid="tool-fields" onClick={() => setWordTool("fields")}>Fields</button>
                <button className={wordTool === "finalize" ? "active" : ""} data-testid="tool-finalize" onClick={() => setWordTool("finalize")}>Finalize</button>
                <button className={wordTool === "redline" ? "active" : ""} data-testid="tool-redline" onClick={() => setWordTool("redline")}>Compare</button>
                <button className={wordTool === "file" ? "active" : ""} data-testid="tool-file" onClick={() => setWordTool("file")}>File email attachments</button>
                <button className={wordTool === "guard" ? "active" : ""} data-testid="tool-guard" onClick={() => setWordTool("guard")}>Check</button>
              </div>
              {isOutlookTool(wordTool) && wordTool !== "matter" && wordTool !== "assistant" && (WORD_TEMPLATES_ENABLED || wordTool !== "template") && (
                <WordOutlookTools
                  tool={wordTool}
                  host={host}
                  docText={docRef.current?.innerText || docHtml.replace(/<[^>]+>/g, "\n")}
                  docHtml={docHtml}
                  matter={matter}
                  matters={shownMatters}
                  emails={shownEmails}
                  mailbox={mailbox}
                  liveMail={liveMail}
                  liveFiles={liveMode}
                  onPickMatter={(n) => void hydrateMatter(n)}
                  onInsertHtml={async (html) => {
                    await insertIntoWordOrPreview(host, html, insertHtmlAtCursor);
                  }}
                  onStatus={setStatus}
                  onEmails={(next) => setEmails(next.length ? next : emails)}
                />
              )}
              {wordTool === "clauses" && (
                <ClausePanel
                  clauses={clauses}
                  setClauses={setClauses}
                  onInsert={async (clause) => {
                    const html = textToHtml(clause.body);
                    if (host === "word") await insertWordHtml(html);
                    insertHtmlAtCursor(html);
                    setStatus(`Inserted “${clause.title}”.`);
                  }}
                />
              )}
              {wordTool === "fields" && (
                <FieldPanel
                  matterNumber={matterNumber}
                  matters={shownMatters}
                  live={liveMode}
                  setMatterNumber={(n) => void hydrateMatter(n)}
                  onSearch={async (q) => {
                    if (liveMode) {
                      const needle = q.trim().toLowerCase();
                      const hits = shownMatters.filter((m) => `${m.number} ${m.title} ${m.fields.clientNames} ${m.fields.propertyAddress}`.toLowerCase().includes(needle));
                      if (hits.length) setMatterNumber(hits[0].number);
                      setStatus(hits.length ? `Found ${hits.length} SharePoint matter(s).` : "No SharePoint matter matched that search.");
                      return;
                    }
                    const res = await fetch(`/api/practicepanther/matters?q=${encodeURIComponent(q)}`);
                    const json = await res.json();
                    if (Array.isArray(json.matters) && json.matters.length) setMatters(json.matters);
                  }}
                  onFill={async () => {
                    const currentMatter = matters.find((m) => m.number === matterNumber) ?? matter;
                    const current = docRef.current?.innerHTML ?? docHtml;
                    const result = fillPlaceholders(current, currentMatter);
                    setDocHtml(sanitizeHtml(result.html));
                    if (host === "word") {
                      await replaceWordPlaceholders([
                        { token: "[CLIENT NAME]", value: currentMatter.fields.clientNames },
                        { token: "[PROPERTY ADDRESS]", value: currentMatter.fields.propertyAddress },
                        { token: "[BLOCK]", value: currentMatter.fields.block },
                        { token: "[LOT]", value: currentMatter.fields.lot },
                        { token: "[PURCHASE PRICE]", value: currentMatter.fields.purchasePrice },
                        { token: "[DEPOSIT]", value: currentMatter.fields.deposit },
                        { token: "[CLOSING DATE]", value: currentMatter.fields.closingDate },
                        { token: "[OPPOSING COUNSEL]", value: currentMatter.fields.opposingCounsel },
                        { token: "[TITLE COMPANY]", value: currentMatter.fields.titleCompany },
                        { token: "[MATTER NUMBER]", value: currentMatter.number },
                      ]);
                    }
                    setStatus(result.remaining.length ? `Filled fields. Remaining blanks: ${result.remaining.join(", ")}` : "All recognized placeholders were filled.");
                  }}
                />
              )}
              {wordTool === "finalize" && (
                <FinalizePanel
                  matter={matters.find((m) => m.number === matterNumber) ?? matter}
                  html={docHtml}
                  onChange={(next) => setDocHtml(sanitizeHtml(next))}
                  host={host}
                  liveFiles={liveMode}
                  watermark={watermark}
                  setWatermark={setWatermark}
                  onStatus={setStatus}
                />
              )}
              {wordTool === "redline" && <RedlinePanel activeText={(docRef.current?.innerText || docHtml.replace(/<[^>]+>/g, "\n"))} />}
              </details>
              {status && <p className="muted" data-testid="status-line">{status}</p>}
            </div>
          </section>
        </div>
      )}

      {workspace === "deploy" && <DeployPanel />}
      {workspace === "settings" && <SettingsPanel graphAccount={graphAccount} liveMail={liveMail} liveMatters={liveMatters} ppConnected={ppConnected} onConnect={() => void connectMicrosoft()} onDisconnect={async () => { await signOut(); setGraphAccount(null); setLiveMail(false); setLiveMatters(false); setAuthError(""); setSharePointPending(false); setMatters(SAMPLE_MATTERS); setEmails(SAMPLE_EMAILS); }} onPpChange={(connected, label) => { setPpConnected(connected); setPpStatus(label); }} />}
    </div>
  );
}

function statusTone(status: string): "ok" | "warn" | "gold" {
  const s = status.toLowerCase();
  if (s.includes("pending") || s.includes("open") || s.includes("review")) return "warn";
  if (s.includes("concluded") || s.includes("filed")) return "ok";
  return "gold";
}

function MatterPanel({ detected, matter, matters, onPick }: { detected?: Matter; matter: Matter; matters: Matter[]; onPick: (n: string) => void }) {
  const current = detected ?? matter;
  const dates = [
    ["AR Concluded", current.dates.arConcluded],
    ["Deposit", current.dates.deposit],
    ["Inspections", current.dates.inspections],
    ["Mortgage Commitment", current.dates.mortgageCommitment],
    ["Estimated Closing", current.dates.estimatedClosing ?? current.dates.signing],
  ] as const;
  return (
    <div className="stack" data-testid="panel-matter">
      <div className="matter-hero">
        <div>
          <div className="matter-kicker">Matter</div>
          <div className="matter-number" data-testid="detected-matter">{current.number}</div>
          <div className="matter-title">{current.title}</div>
        </div>
        <div className="pills">
          <Pill tone={detected ? "ok" : "warn"}>{detected ? "Auto-detected" : "Manual"}</Pill>
          <Pill tone={statusTone(current.status)}>{current.practice.replace("-", " ")}</Pill>
        </div>
      </div>
      <div className="pills">
        <Pill tone={statusTone(current.status)}>{current.status}</Pill>
        <Pill>{current.side}</Pill>
        <Pill tone="gold">{current.site}</Pill>
      </div>
      <label className="field">Switch matter
        <select data-testid="matter-select" value={current.number} onChange={(e) => onPick(e.target.value)}>
          {!current.number && <option value="">No matter selected</option>}
          {matters.map((m) => <option key={m.practicePantherId || m.number} value={m.number}>{m.number} — {m.title}</option>)}
        </select>
      </label>
      <div className="date-grid">
        {dates.map(([label, value]) => (
          <div className="date-tile" key={label}>
            <span>{label}</span>
            <strong>{value ?? "—"}</strong>
          </div>
        ))}
      </div>
      <details className="card" data-testid="pp-events">
        <summary>Calendar</summary>
        {(current.events ?? []).length === 0 && <p className="muted">No calendar milestones on this matter.</p>}
        {(current.events ?? []).map((event) => (
          <div key={event.id} className="date-tile" style={{ marginTop: 6 }}>
            <span>{event.start}</span>
            <strong>{event.subject}</strong>
            {event.location && <div className="muted">{event.location}</div>}
          </div>
        ))}
      </details>
      <details className="card">
        <summary>Contacts</summary>
        <CopyButton value={current.contacts.map((c) => `${c.name} <${c.email}>`).join("; ")} label="Copy all" testId="copy-all-contacts" />
        {current.contacts.map((c) => (
          <div className="contact-row" key={c.email + c.role}>
            <div className="role-tag">{c.role}</div>
            <div>
              <div className="contact-name">{c.name}</div>
              <div className="contact-meta">{c.email}{c.phone ? ` · ${c.phone}` : ""}{c.org ? ` · ${c.org}` : ""}</div>
            </div>
            <div className="icon-actions">
              <CopyButton value={c.email} label="Copy" testId={`copy-${c.role}`} />
              <a className="icon-btn" href={`mailto:${c.email}`}>Email</a>
            </div>
          </div>
        ))}
      </details>
      <div className="quick-actions">
        <a className="btn" data-testid="link-sharepoint" href={current.sharePointUrl} target="_blank" rel="noreferrer">Open SharePoint</a>
        <a className="btn secondary" data-testid="link-practicepanther" href={current.practicePantherUrl} target="_blank" rel="noreferrer">Open PracticePanther</a>
        <CopyButton value={current.number} label="Copy matter no." testId="copy-matter" />
        <CopyButton value={current.fields.propertyAddress} label="Copy address" testId="copy-address" />
      </div>
      {current.source !== "sharepoint" && <p className="muted">Sample matter — not a live firm file.</p>}
    </div>
  );
}

function FilePanel({ email, matter, mailbox, liveMail, liveFiles, onStatus }: { email: SampleEmail; matter: Matter; mailbox: MailboxId; liveMail: boolean; liveFiles: boolean; onStatus: (s: string) => void }) {
  const suggested = suggestFolder(email.subject, email.bodyText, email.attachments.map((a) => a.name));
  const [folder, setFolder] = useState<SharePointFolder>(suggested);
  const [extra, setExtra] = useState<SampleAttachment[]>([]);
  const attachments = [...email.attachments, ...extra];
  const [selected, setSelected] = useState<string[]>(email.attachments.map((a) => a.id));
  const [compress, setCompress] = useState(false);
  const [rename, setRename] = useState(false);
  const [includeEmail, setIncludeEmail] = useState(true);
  const [dragOver, setDragOver] = useState(false);
  const [busy, setBusy] = useState(false);
  const [result, setResult] = useState("");
  const [ok, setOk] = useState(false);
  const files = attachments.filter((a) => selected.includes(a.id));
  const duplicates = findDuplicateNames(files.map((f) => f.name), matter.existingFiles[folder] ?? []);
  const big = oversizedPdfs(files);

  useEffect(() => {
    setFolder(suggestFolder(email.subject, email.bodyText, email.attachments.map((a) => a.name)));
    setSelected(email.attachments.map((a) => a.id));
    setExtra([]);
    setResult("");
    setOk(false);
  }, [email]);

  function addDropped(list: FileList | File[]) {
    const next: SampleAttachment[] = Array.from(list).map((file, i) => ({
      id: `drop-${Date.now()}-${i}`,
      name: file.name,
      sizeBytes: file.size,
      contentType: file.type || "application/octet-stream",
    }));
    setExtra((prev) => [...prev, ...next]);
    setSelected((prev) => [...prev, ...next.map((f) => f.id)]);
  }

  return (
    <div className="stack" data-testid="panel-file">
      <p className="matter-summary"><strong>{matter.number}</strong> · {matter.fields.propertyAddress}</p>
      <p className="muted">Suggested folder: {suggested}</p>
      <div className="folder-chips" data-testid="folder-select">
        {SHAREPOINT_FOLDERS.map((f) => (
          <button
            key={f}
            type="button"
            className={`chip-btn ${folder === f ? "active" : ""}`}
            data-testid={`folder-${f}`}
            onClick={() => setFolder(f)}
          >
            {f}{f === suggested ? " · auto" : ""}
          </button>
        ))}
      </div>
      <select className="muted" aria-label="SharePoint folder" value={folder} onChange={(e) => setFolder(e.target.value as SharePointFolder)} style={{ position: "absolute", opacity: 0, pointerEvents: "none", height: 0 }}>
        {SHAREPOINT_FOLDERS.map((f) => <option key={f}>{f}</option>)}
      </select>
      <div
        className={`dropzone ${dragOver ? "over" : ""}`}
        data-testid="file-dropzone"
        onDragOver={(e) => { e.preventDefault(); setDragOver(true); }}
        onDragLeave={() => setDragOver(false)}
        onDrop={(e) => {
          e.preventDefault();
          setDragOver(false);
          if (e.dataTransfer.files.length) addDropped(e.dataTransfer.files);
        }}
      >
        Drop files here to add them to this filing
        <div style={{ marginTop: 6 }}>
          <input data-testid="file-browse" type="file" multiple onChange={(e) => e.target.files && addDropped(e.target.files)} />
        </div>
      </div>
      {attachments.map((a) => {
        const on = selected.includes(a.id);
        const dup = duplicates.includes(a.name);
        const over = a.name.toLowerCase().endsWith(".pdf") && a.sizeBytes > 25 * 1024 * 1024;
        return (
          <button
            key={a.id}
            type="button"
            className={`file-row ${on ? "selected" : ""}`}
            onClick={() => setSelected((prev) => on ? prev.filter((id) => id !== a.id) : [...prev, a.id])}
          >
            <input type="checkbox" readOnly checked={on} />
            <div>
              <div className="file-name">{a.name}</div>
              <div className="file-meta">{formatBytes(a.sizeBytes)}</div>
            </div>
            <div className="pills">
              {dup && <Pill tone="warn">Duplicate</Pill>}
              {over && <Pill tone="block">Over 25 MB</Pill>}
              {on && <Pill tone="ok">Include</Pill>}
            </div>
          </button>
        );
      })}
      {duplicates.length > 0 && <div className="finding warn" data-testid="duplicate-flag">Already in this folder: {duplicates.join(", ")}</div>}
      {big.length > 0 && <div className="finding warn" data-testid="oversize-flag">PDF over 25 MB: {big.map((f) => `${f.name} (${formatBytes(f.sizeBytes)})`).join(", ")}. Compressed size would be about {formatBytes(compressedSize(big[0].sizeBytes))}.</div>}
      <details>
        <summary>Filing options</summary>
        <Toggle checked={includeEmail} onChange={setIncludeEmail} label="Include the email message (.eml)" testId="include-email-toggle" />
        <Toggle checked={compress} onChange={setCompress} label="Compress PDFs over 25 MB" testId="compress-toggle" />
        <Toggle checked={rename} onChange={setRename} label="If a filename exists, save a dated copy" testId="rename-toggle" />
      </details>
      <button
        className="btn wide"
        data-testid="file-save"
        disabled={busy}
        onClick={async () => {
          setBusy(true);
          const payload = {
            matterNumber: matter.number,
            folder,
            compressOversized: compress,
            allowDuplicateRename: rename,
            files: [
              ...(includeEmail ? [{ name: `${matter.number}-email.eml`, sizeBytes: 12_000, contentType: "message/rfc822" }] : []),
              ...files.map((f) => ({ name: f.name, sizeBytes: f.sizeBytes, contentType: f.contentType })),
            ],
          };
          const res = await fetch("/api/file", { method: "POST", headers: { "content-type": "application/json" }, body: JSON.stringify(payload) });
          const json = await res.json();
          setBusy(false);
          if (!json.ok) {
            setOk(false);
            setResult(json.message || json.error);
            onStatus(json.message || json.error);
            return;
          }
          const msg = `Filed ${json.saved.length} item(s) to ${matter.site} / ${folder}${json.mode === "sample" ? " (sample filing — not written to SharePoint)" : ""}.`;
          setOk(true);
          setResult(msg);
          onStatus(msg);
        }}
      >
        {busy ? "Saving…" : "Save to this matter"}
      </button>
      {result && <div className={`finding ${ok ? "ok" : "warn"}`} data-testid="file-result">{result}</div>}
      <OutlookSharePointAttach matter={matter} mailbox={mailbox} liveMail={liveMail} liveFiles={liveFiles} onStatus={onStatus} />
    </div>
  );
}

function TemplatePanel({ matter, mailbox, host, onInsert }: { matter: Matter; mailbox: MailboxId; host?: HostMode; onInsert: (html: string, subject: string) => void }) {
  const [id, setId] = useState<TemplateId>("buyer-ar-explanation");
  const built = buildTemplate(id, matter, mailbox);
  return (
    <div className="stack" data-testid="panel-template">
      <label className="field">Template
        <select data-testid="template-select" value={id} onChange={(e) => setId(e.target.value as TemplateId)}>
          {TEMPLATE_IDS.map((t) => <option key={t} value={t}>{TEMPLATE_LABELS[t]}</option>)}
        </select>
      </label>
      <p className="muted">Signature for {MAILBOXES[mailbox].email}: {MAILBOXES[mailbox].display}</p>
      <div className="card" data-testid="template-pp-fields">
        <div className="matter-kicker">From PracticePanther · matter {matter.number}</div>
        <div>{matter.fields.clientNames} · {matter.fields.propertyAddress}</div>
        <div className="muted">Price {matter.fields.purchasePrice} · Deposit {matter.fields.deposit} · Closing {matter.fields.closingDate}</div>
        <div className="row" style={{ marginTop: 6 }}>
          {matter.contacts.filter((c) => c.email).slice(0, 4).map((c) => (
            <Pill key={c.email}>{c.role}: {c.email}</Pill>
          ))}
        </div>
      </div>
      <div className="preview-html" data-testid="template-preview" dangerouslySetInnerHTML={{ __html: sanitizeHtml(built.html) }} />
      <button className="btn" data-testid="template-insert" onClick={() => onInsert(built.html, built.subject)}>{host === "word" ? "Insert into document" : "Insert into draft"}</button>
    </div>
  );
}

function GuardPanel({ email, onLoadProblemDraft }: { email: SampleEmail; onLoadProblemDraft: () => void }) {
  const [findings, setFindings] = useState<ReturnType<typeof scanCompose> | null>(null);
  return (
    <div className="stack" data-testid="panel-guard">
      <p>Scan the open compose draft before it is sent.</p>
      <button className="btn secondary" data-testid="guard-load-sample" onClick={onLoadProblemDraft}>
        Load sample problem draft
      </button>
      <button
        className="btn"
        data-testid="guard-scan"
        onClick={() => setFindings(scanCompose({
          subject: email.subject,
          bodyText: email.bodyText,
          bodyHtml: email.bodyHtml,
          to: email.to,
          cc: email.cc,
          attachments: email.attachments,
        }))}
      >
        Run pre-send check
      </button>
      {findings && findings.length === 0 && <div className="finding ok" data-testid="guard-clear">No issues found. The draft is ready to send.</div>}
      {findings?.map((f) => (
        <div key={f.id} className={`finding ${f.severity}`} data-testid={`guard-${f.id}`}>
          <strong>{f.title}</strong>
          <div>{f.detail}</div>
        </div>
      ))}
    </div>
  );
}

function ClausePanel({ clauses, setClauses, onInsert }: { clauses: Clause[]; setClauses: (c: Clause[]) => void; onInsert: (c: Clause) => void }) {
  const [q, setQ] = useState("");
  const [cat, setCat] = useState("All");
  const [edit, setEdit] = useState<Clause | null>(null);
  const categories = ["All", ...new Set(clauses.map((c) => c.category))];
  const filtered = clauses.filter((c) => (cat === "All" || c.category === cat) && `${c.title} ${c.body}`.toLowerCase().includes(q.toLowerCase()));
  return (
    <div className="stack" data-testid="panel-clauses">
      <input data-testid="clause-search" type="search" placeholder="Search clauses" value={q} onChange={(e) => setQ(e.target.value)} />
      <select data-testid="clause-category" value={cat} onChange={(e) => setCat(e.target.value)}>
        {categories.map((c) => <option key={c}>{c}</option>)}
      </select>
      {filtered.map((c) => (
        <div key={c.id} className="card">
          <strong>{c.title}</strong>
          <div className="muted">{c.category}</div>
          <p>{c.body}</p>
          <div className="row">
            <button className="btn" data-testid={`insert-${c.id}`} onClick={() => onInsert(c)}>Insert at cursor</button>
            <button className="btn secondary" data-testid={`edit-${c.id}`} onClick={() => setEdit(c)}>Edit</button>
          </div>
        </div>
      ))}
      {edit && (
        <div className="card" data-testid="clause-editor">
          <label className="field">Title<input type="text" value={edit.title} onChange={(e) => setEdit({ ...edit, title: e.target.value })} /></label>
          <label className="field">Category<input type="text" value={edit.category} onChange={(e) => setEdit({ ...edit, category: e.target.value })} /></label>
          <label className="field">Text<textarea value={edit.body} onChange={(e) => setEdit({ ...edit, body: e.target.value })} /></label>
          <div className="row">
            <button className="btn" data-testid="clause-save" onClick={async () => {
              await fetch("/api/clauses", { method: "PUT", headers: { "content-type": "application/json" }, body: JSON.stringify(edit) });
              setClauses(clauses.map((c) => c.id === edit.id ? edit : c));
              setEdit(null);
            }}>Save clause</button>
            <button className="btn secondary" onClick={() => setEdit(null)}>Cancel</button>
          </div>
        </div>
      )}
      <button className="btn secondary" data-testid="clause-reset" onClick={async () => {
        const res = await fetch("/api/clauses", { method: "POST", headers: { "content-type": "application/json" }, body: JSON.stringify({ action: "reset" }) });
        const json = await res.json();
        if (json.clauses) setClauses(json.clauses);
      }}>Restore firm clauses</button>
    </div>
  );
}

function FieldPanel({ matterNumber, matters, live, setMatterNumber, onSearch, onFill }: { matterNumber: string; matters: Matter[]; live: boolean; setMatterNumber: (n: string) => void; onSearch: (q: string) => void; onFill: () => void }) {
  const matter = matters.find((m) => m.number === matterNumber) ?? matters[0];
  const [q, setQ] = useState("");
  if (!matter) return <p className="muted">No live matter is selected.</p>;
  return (
    <div className="stack" data-testid="panel-fields">
      <label className="field">{live ? "Search SharePoint matters" : "Search matters"}
        <input data-testid="pp-matter-search" type="search" value={q} placeholder="Matter number, client, or address" onChange={(e) => setQ(e.target.value)} onKeyDown={(e) => { if (e.key === "Enter") onSearch(q); }} />
      </label>
      <button className="btn secondary" data-testid="pp-matter-search-btn" onClick={() => onSearch(q)}>{live ? "Search SharePoint" : "Search matters"}</button>
      <label className="field">Matter
        <select data-testid="field-matter" value={matterNumber} onChange={(e) => setMatterNumber(e.target.value)}>
          {matters.map((m) => <option key={m.practicePantherId || m.number} value={m.number}>{m.number} — {m.title}</option>)}
        </select>
      </label>
      <p className="muted">{matter.source === "sharepoint" ? "SharePoint matter fields" : matter.source === "practicepanther" ? "Live PracticePanther fields" : "Sample fields — not a live firm file"} · {matter.practicePantherUrl ? <a href={matter.practicePantherUrl} target="_blank" rel="noreferrer">Open matter</a> : "PracticePanther pending"}</p>
      <dl className="kv">
        <dt>Client</dt><dd>{matter.fields.clientNames}</dd>
        <dt>Property</dt><dd>{matter.fields.propertyAddress}</dd>
        <dt>Block / Lot</dt><dd>{matter.fields.block} / {matter.fields.lot}</dd>
        <dt>Price / Deposit</dt><dd>{matter.fields.purchasePrice} / {matter.fields.deposit}</dd>
        <dt>Closing</dt><dd>{matter.fields.closingDate}</dd>
        <dt>Opposing counsel</dt><dd>{matter.fields.opposingCounsel}</dd>
        <dt>Title</dt><dd>{matter.fields.titleCompany}</dd>
      </dl>
      <button className="btn" data-testid="fill-fields" onClick={onFill}>Fill placeholders</button>
    </div>
  );
}

function FinalizePanel({ matter, html, onChange, host, liveFiles, watermark, setWatermark, onStatus }: { matter: Matter; html: string; onChange: (h: string) => void; host: HostMode; liveFiles: boolean; watermark: boolean; setWatermark: (v: boolean) => void; onStatus: (s: string) => void }) {
  const [archive, setArchive] = useState(matter.practice === "estate");
  const [toc, setToc] = useState(false);
  const [pages, setPages] = useState(false);
  const text = html.replace(/<[^>]+>/g, "\n");
  const blanks = remainingBlanks(html);
  return (
    <div className="stack" data-testid="panel-finalize">
      <label className="row"><input data-testid="watermark-toggle" type="checkbox" checked={watermark} onChange={async (e) => {
        setWatermark(e.target.checked);
        if (host === "word") await setWordWatermark(e.target.checked);
      }} /> Diagonal DRAFT watermark</label>
      {watermark && <div className="muted">Watermark is on for this draft.</div>}
      <button className="btn secondary" data-testid="strip-highlights" onClick={async () => {
        onChange(stripHighlights(html));
        if (host === "word") await stripWordHighlights();
        onStatus("Yellow highlights removed.");
      }}>Strip yellow highlights</button>
      <button className="btn secondary" data-testid="update-toc" onClick={() => { setToc(true); setPages(true); onStatus("Table of contents updated. Cover and TOC stay unnumbered; body starts at page 1."); }}>Update TOC and page numbering</button>
      {toc && <div className="card" data-testid="toc-preview"><strong>Contents</strong><div>1. Document body .......... 1</div></div>}
      {pages && <div className="muted" data-testid="page-note">Cover page and TOC: unnumbered. Body starts at Page 1.</div>}
      {blanks.length > 0 && <div className="finding warn">Remaining blanks: {blanks.join(", ")}</div>}
      {matter.practice === "estate" && (
        <label className="row"><input data-testid="archive-toggle" type="checkbox" checked={archive} onChange={(e) => setArchive(e.target.checked)} /> Archive older estate drafts to 2. Drafts/Old Drafts</label>
      )}
      <button className="btn" data-testid="finalize-publish" onClick={async () => {
        const clean = stripHighlights(html);
        onChange(clean);
        const res = await fetch("/api/pdf", { method: "POST", headers: { "content-type": "application/json" }, body: JSON.stringify({ title: matter.title, text: clean.replace(/<[^>]+>/g, "\n"), watermark }) });
        const blob = await res.blob();
        const url = URL.createObjectURL(blob);
        const a = document.createElement("a");
        a.href = url;
        a.download = `${matter.number}-final.pdf`;
        a.click();
        URL.revokeObjectURL(url);
        const folder = archive ? "2. Drafts" : "Closing";
        if (liveFiles) {
          const bytes = new Uint8Array(await blob.arrayBuffer());
          await uploadMatterFile({
            matter,
            folder,
            filename: `${matter.number}-final.pdf`,
            bytes,
            confirmDatedCopy: window.confirm(`Save ${matter.number}-final.pdf to ${matter.site} / ${folder}? Existing files are never overwritten.`),
          });
          onStatus(`Clean PDF saved to ${matter.site} / ${folder}.`);
        } else {
          await fetch("/api/file", {
            method: "POST",
            headers: { "content-type": "application/json" },
            body: JSON.stringify({
              matterNumber: matter.number,
              folder,
              allowDuplicateRename: true,
              compressOversized: true,
              files: [{ name: `${matter.number}-final.pdf`, sizeBytes: blob.size, contentType: "application/pdf" }],
            }),
          });
          onStatus(`Sample filing only: clean PDF was prepared and not written to SharePoint.`);
        }
      }}>Finalize, export PDF, and save to SharePoint</button>
      <p className="muted">Current draft length: {text.trim().length} characters.</p>
    </div>
  );
}

function RedlinePanel({ activeText }: { activeText: string }) {
  const [ours, setOurs] = useState(SAMPLE_OUR_RIDER);
  const [theirs, setTheirs] = useState(SAMPLE_OPPOSING_REDLINE);
  const [html, setHtml] = useState("");
  return (
    <div className="stack" data-testid="panel-redline">
      <button className="btn secondary" data-testid="use-active-doc" onClick={() => setOurs(activeText)}>Use open document as our rider</button>
      <label className="field">Our rider<textarea data-testid="our-rider" value={ours} onChange={(e) => setOurs(e.target.value)} /></label>
      <label className="field">Opposing redline or response<textarea data-testid="opposing-rider" value={theirs} onChange={(e) => setTheirs(e.target.value)} /></label>
      <label className="field">Upload opposing .docx or .txt
        <input data-testid="redline-upload" type="file" accept=".docx,.txt" onChange={async (e) => {
          const file = e.target.files?.[0];
          if (!file) return;
          if (file.name.endsWith(".docx")) setTheirs(await extractDocxText(await file.arrayBuffer()));
          else setTheirs(await file.text());
        }} />
      </label>
      <button className="btn" data-testid="redline-run" onClick={() => setHtml(comparisonTableHtml(compareRiders(ours, theirs)))}>Build comparison table</button>
      {html && (
        <>
          <div data-testid="redline-table" dangerouslySetInnerHTML={{ __html: sanitizeHtml(html) }} />
          <button className="btn secondary" data-testid="copy-table" onClick={() => navigator.clipboard.writeText(html)}>Copy HTML for Outlook</button>
        </>
      )}
    </div>
  );
}

function DeployPanel() {
  return (
    <div className="shell">
      <section className="panel" style={{ gridColumn: "1 / -1" }}>
        <div className="panel-h"><h2>Deploy to Microsoft 365</h2></div>
        <div className="panel-b stack" data-testid="panel-deploy">
          <p>Download the manifests for this live host, then sideload them in the Microsoft 365 Admin Center for tejas@, support@, and attorney@.</p>
          <div className="row">
            <a className="btn" data-testid="download-outlook-manifest" href={(process.env.NEXT_PUBLIC_BASE_PATH ?? "") + "/manifest-outlook.xml"}>Download manifest-outlook.xml</a>
            <a className="btn" data-testid="download-word-manifest" href={(process.env.NEXT_PUBLIC_BASE_PATH ?? "") + "/manifest-word.xml"}>Download manifest-word.xml</a>
          </div>
          <ol className="steps">
            <li>Sign in to the Microsoft 365 Admin Center as a Global or Exchange/SharePoint admin.</li>
            <li>Open Settings → Integrated apps → Upload custom apps.</li>
            <li>Choose Office Add-in, upload <code>manifest-outlook.xml</code>, and assign it to tejas@kapadialaw.com, support@kapadialaw.com, and attorney@kapadialaw.com. Use Fixed deployment if the buttons should stay on the ribbon.</li>
            <li>Repeat the upload for <code>manifest-word.xml</code> and assign the same three mailboxes.</li>
            <li>Also deploy the firm’s other Outlook add-ins if they are not already assigned: Find &amp; Attach (SharePoint) and Email Search.</li>
            <li>Ask each user to restart Outlook and Word. Outlook shows Matter, File, Templates, and Pre-Send. Word shows Matter, File, and Check Draft. Word templates are off for now.</li>
            <li>If an add-in is under More apps, the user opens More apps, right-clicks the add-in, and chooses Pin. Microsoft does not let an add-in pin itself or pin another firm app.</li>
            <li>Until Microsoft 365 sign-in succeeds, sample matters stay labeled as sample data.</li>
          </ol>
          <h3>Pin apps that sit under More apps</h3>
          <ol className="steps">
            <li>In Outlook, open a message and choose More apps on the ribbon, or Apps on the message action bar.</li>
            <li>Right-click Kapadia Law, Find &amp; Attach, or Email Search and choose Pin. The pinned app then appears on the ribbon and action bar.</li>
            <li>An admin cannot force-pin Outlook apps for every user. Centralized deployment can keep an add-in available or fixed on the ribbon, and each user still pins from More apps if it is not already visible.</li>
          </ol>
          <p className="muted">The manifests point at this app’s current host. If the published address changes, download the XML files again.</p>
          <h3>Connect PracticePanther</h3>
          <ol className="steps">
            <li>Ask PracticePanther for an API application. They issue a client ID and client secret.</li>
            <li>Register this redirect URI with PracticePanther: <code>/api/practicepanther/oauth/callback</code> on this app’s published HTTPS address.</li>
            <li>Add <code>PRACTICEPANTHER_CLIENT_ID</code> and <code>PRACTICEPANTHER_CLIENT_SECRET</code> in App Secrets, or paste a bearer token on the Connection tab.</li>
            <li>Open Connection and choose Connect PracticePanther. Sign in and approve access.</li>
            <li>The header badge changes to PracticePanther: connected. Matter Context, templates, filing, and Word field fill then use live matters.</li>
          </ol>
        </div>
      </section>
    </div>
  );
}

function SettingsPanel({ graphAccount, liveMail, liveMatters, ppConnected, onConnect, onDisconnect, onPpChange }: { graphAccount: string | null; liveMail: boolean; liveMatters: boolean; ppConnected: boolean; onConnect: () => void; onDisconnect: () => void; onPpChange: (connected: boolean, label: string) => void }) {
  const graphDetail = graphConnectionNotice(graphAccount, liveMail, liveMatters);
  const [token, setToken] = useState("");
  const [ppDetail, setPpDetail] = useState("Checking PracticePanther…");
  const [oauthReady, setOauthReady] = useState(false);
  useEffect(() => {
    fetch("/api/practicepanther/status").then((r) => r.json()).then((j) => {
      setPpDetail(j.detail ?? "");
      setOauthReady(Boolean(j.oauthReady));
    }).catch(() => setPpDetail("PracticePanther status is unavailable. Sample matters remain in use."));
  }, [ppConnected]);
  return (
    <div className="shell">
      <section className="panel" style={{ gridColumn: "1 / -1" }}>
        <div className="panel-h"><h2>Connections</h2></div>
        <div className="panel-b stack" data-testid="panel-settings">
          <h3>PracticePanther</h3>
          <p data-testid="pp-detail">{ppDetail}</p>
          <ol className="steps">
            <li>Request PracticePanther API access and note the client ID and client secret.</li>
            <li>Give PracticePanther this app’s callback URL, ending in <code>/api/practicepanther/oauth/callback</code>.</li>
            <li>Store <code>PRACTICEPANTHER_CLIENT_ID</code>, <code>PRACTICEPANTHER_CLIENT_SECRET</code>, and optionally <code>PRACTICEPANTHER_API_TOKEN</code> as app secrets. The token is a bearer credential for <code>https://app.practicepanther.com/api/v2/</code>.</li>
            <li>If the client ID and secret are set, use Connect PracticePanther and approve the OAuth screen at <code>https://app.practicepanther.com/OAuth/Authorize</code>.</li>
            <li>Until a connection works, every tool keeps using the sample PracticePanther matters.</li>
          </ol>
          <div className="row">
            <a className={`btn ${oauthReady ? "" : "secondary"}`} data-testid="pp-oauth-start" href="/api/practicepanther/oauth/start">Connect PracticePanther</a>
            <button className="btn secondary" data-testid="pp-disconnect" onClick={async () => {
              await fetch("/api/practicepanther/token", { method: "POST", headers: { "content-type": "application/json" }, body: JSON.stringify({ action: "disconnect" }) });
              onPpChange(false, "PracticePanther: sample data");
              setPpDetail("PracticePanther disconnected. Sample matters are in use.");
            }}>Disconnect</button>
          </div>
          <label className="field">Bearer API token
            <input data-testid="pp-token" type="password" value={token} onChange={(e) => setToken(e.target.value)} placeholder="Paste a PracticePanther bearer token" />
          </label>
          <button className="btn" data-testid="pp-save-token" onClick={async () => {
            const res = await fetch("/api/practicepanther/token", { method: "POST", headers: { "content-type": "application/json" }, body: JSON.stringify({ token }) });
            const json = await res.json();
            setToken("");
            if (!res.ok) {
              setPpDetail(json.error || "Could not save the token.");
              return;
            }
            const status = await fetch("/api/practicepanther/status").then((r) => r.json());
            onPpChange(Boolean(status.connected), status.connected ? "PracticePanther: connected" : "PracticePanther: sample data");
            setPpDetail(status.detail);
          }}>Save bearer token</button>
          <h3>Microsoft Graph connection</h3>
          {graphDetail && <p data-testid="graph-detail">{graphDetail}</p>}
          <p>{graphAccount || liveMail || liveMatters ? `Signed in as ${graphAccount || "Microsoft 365"}.` : "Not signed in. Sample matters are labeled as sample data."}</p>
          <div className="row">
            <button className="btn" data-testid="graph-signin" onClick={onConnect}>Sign in with Microsoft 365</button>
            <button className="btn secondary" data-testid="graph-signout" onClick={onDisconnect}>Sign out</button>
          </div>
          <p>This static site uses the firm’s existing public Entra app registrations and Microsoft sign-in. No client secret is stored here. Personal Outlook.com accounts are rejected.</p>
          <p>SharePoint sites used by the firm:</p>
          <ul>
            <li>kapadialaw.sharepoint.com/sites/RealEstateFiles — Case Milestones</li>
            <li>kapadialaw.sharepoint.com/sites/Lease</li>
            <li>kapadialaw.sharepoint.com/sites/EstateProbate</li>
            <li>kapadialaw.sharepoint.com/sites/Litigation</li>
          </ul>
          <p>An Entra admin must add this site’s redirect URI to the existing Email Search and Find &amp; Attach app registrations, and grant Mail.ReadWrite so the add-in can save unsent drafts. Drafts are never sent automatically, and reading a message does not change its read/unread state.</p>
          <div className="preview-html" dangerouslySetInnerHTML={{ __html: sanitizeHtml(signatureHtml("tejas")) }} />
        </div>
      </section>
    </div>
  );
}
