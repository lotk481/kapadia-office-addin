"use client";

import { useEffect, useState } from "react";
import { MAILBOXES, signatureHtml } from "@/lib/signatures";
import { bytesToBase64, contentTypeForName, type DraftAttachment } from "@/lib/draftMail";
import { scanCompose } from "@/lib/guardrails";
import {
  createUnsentDraft,
  downloadSharePointEntry,
  listMatterSharePointEntries,
  searchMatterEmails,
  type SharePointEntry,
} from "@/lib/graphLive";
import { attachOutlookBase64, getWordDocumentFile, outlookComposeReady } from "@/lib/officeHost";
import { sanitizeHtml } from "@/lib/sanitizeHtml";
import { SHAREPOINT_FOLDERS, type MailboxId, type Matter, type SampleEmail } from "@/lib/types";
import {
  defaultDraftRecipients,
  draftSubject,
  joinAddresses,
  matterDraftContacts,
  splitAddresses,
  toggleAddress,
} from "@/lib/draftRecipients";

export function SharePointFilePicker({
  matter,
  liveFiles,
  selected,
  onChange,
}: {
  matter: Matter;
  liveFiles: boolean;
  selected: SharePointEntry[];
  onChange: (next: SharePointEntry[]) => void;
}) {
  const [folder, setFolder] = useState("");
  const [entries, setEntries] = useState<SharePointEntry[]>([]);
  const [detail, setDetail] = useState(liveFiles ? "Loading SharePoint files…" : "Sign in to browse live SharePoint files. Sample names are shown until then.");

  useEffect(() => {
    let cancelled = false;
    async function load() {
      if (!liveFiles) {
        const names = folder ? matter.existingFiles[folder] ?? [] : Object.values(matter.existingFiles).flat();
        if (!cancelled) {
          setEntries(names.map((name, index) => ({ id: `sample-${folder}-${index}`, name, folder: false, sizeBytes: 0, driveId: "sample" })));
          setDetail("Sample SharePoint names. Sign in to attach the real files.");
        }
        return;
      }
      setDetail("Loading SharePoint files…");
      try {
        const next = await listMatterSharePointEntries(matter, folder);
        if (!cancelled) {
          setEntries(next.filter((entry) => !entry.folder));
          setDetail(next.length ? `${matter.site} · ${matter.number}${folder ? ` / ${folder}` : ""}` : "No files in this matter folder.");
        }
      } catch (error) {
        if (!cancelled) {
          setEntries([]);
          setDetail(error instanceof Error ? error.message : "Could not list SharePoint files.");
        }
      }
    }
    void load();
    return () => {
      cancelled = true;
    };
  }, [folder, liveFiles, matter]);

  function toggle(entry: SharePointEntry) {
    const exists = selected.some((item) => item.id === entry.id);
    onChange(exists ? selected.filter((item) => item.id !== entry.id) : [...selected, entry]);
  }

  return (
    <div className="stack" data-testid="sharepoint-picker">
      <div className="folder-chips">
        <button type="button" className={`chip-btn ${folder === "" ? "active" : ""}`} onClick={() => setFolder("")}>Matter folder</button>
        {SHAREPOINT_FOLDERS.map((name) => (
          <button key={name} type="button" className={`chip-btn ${folder === name ? "active" : ""}`} onClick={() => setFolder(name)}>{name}</button>
        ))}
      </div>
      <p className="muted" data-testid="sharepoint-picker-detail">{detail}</p>
      <div className="file-pick-list">
        {entries.map((entry) => (
          <label key={entry.id} className="row">
            <input
              type="checkbox"
              data-testid={`sharepoint-file-${entry.name}`}
              checked={selected.some((item) => item.id === entry.id)}
              onChange={() => toggle(entry)}
            />
            {entry.name}
          </label>
        ))}
      </div>
    </div>
  );
}

async function attachmentsFromSharePoint(selected: SharePointEntry[], liveFiles: boolean): Promise<DraftAttachment[]> {
  if (!selected.length) return [];
  if (!liveFiles) throw new Error("Sign in to Microsoft 365 to attach live SharePoint files.");
  const files: DraftAttachment[] = [];
  for (const entry of selected) {
    const bytes = await downloadSharePointEntry(entry);
    files.push({ name: entry.name, contentType: contentTypeForName(entry.name), contentBytes: bytesToBase64(bytes) });
  }
  return files;
}

export function WordOutlookDraftForm({
  matter,
  mailbox,
  host,
  docHtml,
  docText,
  liveMail,
  liveFiles,
  emails,
  documentTitle,
  onStatus,
}: {
  matter: Matter;
  mailbox: MailboxId;
  host: string;
  docHtml: string;
  docText: string;
  liveMail: boolean;
  liveFiles: boolean;
  emails: SampleEmail[];
  documentTitle: string;
  onStatus: (status: string) => void;
}) {
  const [to, setTo] = useState("");
  const [cc, setCc] = useState("support@kapadialaw.com");
  const [subject, setSubject] = useState(draftSubject(matter, documentTitle));
  const [body, setBody] = useState("Please see the attached document.");
  const [attachDoc, setAttachDoc] = useState(true);
  const [picked, setPicked] = useState<SharePointEntry[]>([]);
  const [busy, setBusy] = useState(false);
  const [draftLink, setDraftLink] = useState("");
  const [confirmation, setConfirmation] = useState("");
  const [contacts, setContacts] = useState(() => matterDraftContacts(matter, emails));
  const [recipientNote, setRecipientNote] = useState("");

  useEffect(() => {
    let cancelled = false;
    async function fill() {
      let related = emails;
      if (liveMail) {
        try {
          const found = await searchMatterEmails(matter.number, MAILBOXES[mailbox].email);
          if (found.length) related = found;
        } catch {
          /* Matter contacts still fill the draft if Outlook search is unavailable. */
        }
      }
      if (cancelled) return;
      const next = matterDraftContacts(matter, related);
      const defaults = defaultDraftRecipients(next);
      setContacts(next);
      setTo(joinAddresses(defaults.to));
      setCc(joinAddresses(defaults.cc));
      setSubject(draftSubject(matter, documentTitle));
      setRecipientNote(defaults.to.length ? "" : "No contact email found on this matter—enter manually");
      setDraftLink("");
      setConfirmation("");
    }
    void fill();
    return () => {
      cancelled = true;
    };
  }, [matter, emails, liveMail, mailbox, documentTitle]);

  return (
    <div className="stack" data-testid="word-outlook-draft">
      <p className="muted">Saves an unsent draft with this document attached.</p>
      <label className="field">To
        <input data-testid="word-draft-to" type="text" value={to} onChange={(e) => setTo(e.target.value)} placeholder="Client email" />
      </label>
      {recipientNote && <p className="muted" data-testid="word-draft-no-email">{recipientNote}</p>}
      <label className="field">CC
        <input data-testid="word-draft-cc" type="text" value={cc} onChange={(e) => setCc(e.target.value)} placeholder="support@kapadialaw.com" />
      </label>
      {contacts.length > 0 && (
        <details>
          <summary>Change recipients</summary>
        <div className="contact-chips" data-testid="word-draft-contacts">
          {contacts.map((contact) => {
            const inTo = splitAddresses(to).map((item) => item.toLowerCase()).includes(contact.email);
            const inCc = splitAddresses(cc).map((item) => item.toLowerCase()).includes(contact.email);
            return (
              <div key={contact.email} className="contact-chip">
                <span>{contact.name === contact.email ? contact.email : `${contact.name} · ${contact.email}`}</span>
                <button type="button" className={`chip-btn ${inTo ? "active" : ""}`} onClick={() => {
                  setTo(toggleAddress(to, contact.email, inTo));
                  if (!inTo) setCc(toggleAddress(cc, contact.email, true));
                }}>To</button>
                <button type="button" className={`chip-btn ${inCc ? "active" : ""}`} onClick={() => {
                  setCc(toggleAddress(cc, contact.email, inCc));
                  if (!inCc) setTo(toggleAddress(to, contact.email, true));
                }}>CC</button>
              </div>
            );
          })}
        </div>
        </details>
      )}
      <label className="field">Subject
        <input data-testid="word-draft-subject" type="text" value={subject} onChange={(e) => setSubject(e.target.value)} />
      </label>
      <label className="field">Body
        <textarea data-testid="word-draft-body" value={body} onChange={(e) => setBody(e.target.value)} />
      </label>
      <label className="row">
        <input data-testid="word-draft-attach-doc" type="checkbox" checked={attachDoc} onChange={(e) => setAttachDoc(e.target.checked)} />
        Attach the open Word document (.docx)
      </label>
      <details>
        <summary>Attach SharePoint files</summary>
        <SharePointFilePicker matter={matter} liveFiles={liveFiles} selected={picked} onChange={setPicked} />
      </details>
      <button
        className="btn gold"
        data-testid="word-create-unsent-draft"
        disabled={busy}
        onClick={async () => {
          setBusy(true);
          setDraftLink("");
          setConfirmation("");
          try {
            const attachments: DraftAttachment[] = [];
            if (attachDoc) {
              const file = host === "word" ? await getWordDocumentFile() : null;
              const bytes = file?.bytes ?? new TextEncoder().encode(docText || docHtml);
              attachments.push({
                name: file?.name || `${matter.number}-document.docx`,
                contentType: contentTypeForName(file?.name || "document.docx"),
                contentBytes: bytesToBase64(bytes),
              });
            }
            attachments.push(...await attachmentsFromSharePoint(picked, liveFiles));
            const html = `<div style="font-family:'Times New Roman',Times,serif;font-size:11pt">${sanitizeHtml(body).replace(/\n/g, "<br>")}${signatureHtml(mailbox)}</div>`;
            const scan = scanCompose({
              subject,
              bodyText: body,
              bodyHtml: html,
              to: splitAddresses(to),
              cc: splitAddresses(cc),
              attachments: attachments.map((file) => ({ name: file.name, sizeBytes: Math.ceil(file.contentBytes.length * 0.75) })),
            });
            const blocked = scan.find((finding) => finding.severity === "block");
            if (blocked) throw new Error(blocked.detail);
            if (!liveMail) {
              const message = "Sample mode: the unsent draft was prepared locally and was not saved or sent. Sign in to Microsoft 365 to save it in Outlook Drafts.";
              setConfirmation(message);
              onStatus(message);
              return;
            }
            const draft = await createUnsentDraft({
              fromMailbox: MAILBOXES[mailbox].email,
              to: splitAddresses(to),
              cc: splitAddresses(cc),
              subject,
              html,
              attachments,
            });
            const message = "Unsent Outlook draft saved in Drafts. Nothing was sent.";
            setConfirmation(message);
            setDraftLink(draft.webLink || "");
            onStatus(message);
          } catch (error) {
            const message = error instanceof Error ? error.message : "Could not create the draft.";
            setConfirmation(message);
            onStatus(message);
          } finally {
            setBusy(false);
          }
        }}
      >
        {busy ? "Saving draft…" : "Save Outlook draft"}
      </button>
      {confirmation && (
        <div className="finding ok" data-testid="word-draft-confirmation">
          {confirmation}
          {draftLink && (
            <>
              {" "}
              <a data-testid="word-draft-link" href={draftLink} target="_blank" rel="noreferrer">Open draft in Outlook</a>
            </>
          )}
        </div>
      )}
    </div>
  );
}

export function OutlookSharePointAttach({
  matter,
  mailbox,
  liveMail,
  liveFiles,
  onStatus,
}: {
  matter: Matter;
  mailbox: MailboxId;
  liveMail: boolean;
  liveFiles: boolean;
  onStatus: (status: string) => void;
}) {
  const [picked, setPicked] = useState<SharePointEntry[]>([]);
  const [busy, setBusy] = useState(false);
  const [draftLink, setDraftLink] = useState("");

  return (
    <div className="stack" data-testid="outlook-sharepoint-attach">
      <h3>Attach from SharePoint</h3>
      <p className="muted">Attach matter files to the open Outlook draft, or save a new unsent draft. Nothing is sent.</p>
      <SharePointFilePicker matter={matter} liveFiles={liveFiles} selected={picked} onChange={setPicked} />
      <button
        className="btn"
        data-testid="outlook-attach-sharepoint"
        disabled={busy || picked.length === 0}
        onClick={async () => {
          setBusy(true);
          setDraftLink("");
          try {
            const files = await attachmentsFromSharePoint(picked, liveFiles);
            if (outlookComposeReady()) {
              for (const file of files) {
                const ok = await attachOutlookBase64(file.name, file.contentBytes);
                if (!ok) throw new Error(`Outlook could not attach ${file.name}.`);
              }
              onStatus(`Attached ${files.length} SharePoint file(s) to this Outlook draft. Nothing was sent.`);
              return;
            }
            if (!liveMail) {
              onStatus("Sample mode: SharePoint files were not attached. Sign in, or open an Outlook draft, to attach them.");
              return;
            }
            const draft = await createUnsentDraft({
              fromMailbox: MAILBOXES[mailbox].email,
              to: [],
              cc: [],
              subject: `${matter.number} — ${matter.title}`,
              html: `<div style="font-family:'Times New Roman',Times,serif;font-size:11pt">Please see the attached SharePoint files.${signatureHtml(mailbox)}</div>`,
              attachments: files,
            });
            setDraftLink(draft.webLink || "");
            onStatus("Unsent Outlook draft saved in Drafts with the SharePoint files. Nothing was sent.");
          } catch (error) {
            onStatus(error instanceof Error ? error.message : "Could not attach the SharePoint files.");
          } finally {
            setBusy(false);
          }
        }}
      >
        {busy ? "Attaching…" : "Attach selected SharePoint files"}
      </button>
      {draftLink && <a data-testid="outlook-draft-link" href={draftLink} target="_blank" rel="noreferrer">Open draft in Outlook</a>}
    </div>
  );
}
