"use client";

import { useMemo, useState } from "react";
import { detectMatter } from "@/lib/matterDetect";
import { scanCompose } from "@/lib/guardrails";
import { TEMPLATE_IDS, TEMPLATE_LABELS, buildTemplate, type TemplateId } from "@/lib/templates";
import { MAILBOXES, signatureHtml } from "@/lib/signatures";
import { sanitizeHtml, textToHtml } from "@/lib/sanitizeHtml";
import { SHAREPOINT_FOLDERS, type MailboxId, type Matter, type SampleEmail, type SharePointFolder } from "@/lib/types";
import { suggestFolder } from "@/lib/filing";
import { bytesToBase64 } from "@/lib/draftMail";
import { createUnsentDraft, downloadAttachment, readEmail, searchMatterEmails, uploadMatterFile } from "@/lib/graphLive";
import { getWordDocumentFile, insertWordHtml } from "@/lib/officeHost";
import { Pill } from "@/components/ui";
import { WORD_TEMPLATES_ENABLED } from "@/lib/featureFlags";
import { WordOutlookDraftForm } from "@/components/SharePointAttach";

type OutlookTool = "matter" | "file" | "template" | "guard";

export function WordOutlookTools({
  tool,
  host,
  docText,
  docHtml,
  matter,
  matters,
  emails,
  mailbox,
  liveMail,
  liveFiles,
  onPickMatter,
  onInsertHtml,
  onStatus,
  onEmails,
}: {
  tool: OutlookTool;
  host: "outlook" | "word" | "browser";
  docText: string;
  docHtml: string;
  matter: Matter;
  matters: Matter[];
  emails: SampleEmail[];
  mailbox: MailboxId;
  liveMail: boolean;
  liveFiles: boolean;
  onPickMatter: (n: string) => void;
  onInsertHtml: (html: string) => Promise<void>;
  onStatus: (s: string) => void;
  onEmails: (emails: SampleEmail[]) => void;
}) {
  const detected = useMemo(() => detectMatter(`${docText}\n${matter.number}`, matters), [docText, matter.number, matters]);
  const current = detected ?? matter;
  const related = emails.filter((item) => `${item.subject}\n${item.bodyText}`.includes(current.number));
  const [selectedEmail, setSelectedEmail] = useState<SampleEmail | null>(related[0] ?? emails[0] ?? null);
  const [busy, setBusy] = useState(false);
  const [templateId, setTemplateId] = useState<TemplateId>("buyer-ar-explanation");
  const [folder, setFolder] = useState<SharePointFolder>(suggestFolder(current.title, docText, []));
  const [findings, setFindings] = useState<ReturnType<typeof scanCompose> | null>(null);
  const [draftTo, setDraftTo] = useState(current.contacts.find((c) => c.role === "client")?.email ?? "");
  const built = buildTemplate(templateId, current, mailbox);

  async function refreshEmails() {
    if (!liveMail) {
      onStatus("Sample related emails are shown until Microsoft 365 sign-in succeeds.");
      return;
    }
    setBusy(true);
    try {
      const found = await searchMatterEmails(current.number, MAILBOXES[mailbox].email);
      onEmails(found);
      setSelectedEmail(found[0] ?? null);
      onStatus(found.length ? `Loaded ${found.length} related Outlook message(s). Read state was not changed.` : "No related Outlook messages were found.");
    } catch (error) {
      onStatus(error instanceof Error ? error.message : "Could not load Outlook messages.");
    } finally {
      setBusy(false);
    }
  }

  async function openEmail(item: SampleEmail) {
    if (item.live && item.graphId && item.mailbox) {
      try {
        const full = await readEmail(item.mailbox, item.graphId);
        setSelectedEmail(full);
        return;
      } catch (error) {
        onStatus(error instanceof Error ? error.message : "Could not open that message.");
      }
    }
    setSelectedEmail(item);
  }

  return (
    <div className="stack" data-testid="word-outlook-tools">
      {tool === "matter" && (
        <div className="stack" data-testid="panel-matter">
          <div className="matter-hero">
            <div>
              <div className="matter-kicker">Matter from this document</div>
              <div className="matter-number" data-testid="detected-matter">{current.number}</div>
              <div className="matter-title">{current.title}</div>
            </div>
            <Pill tone={detected ? "ok" : "warn"}>{detected ? "Auto-detected" : "Manual"}</Pill>
          </div>
          <p className="muted">
            Source: {current.source === "sharepoint" ? "SharePoint Case Milestones / tracking list" : current.source === "practicepanther" ? "Live PracticePanther" : "Sample record — not a live firm file"}
          </p>
          <label className="field">Switch matter
            <select data-testid="matter-select" value={current.number} onChange={(e) => onPickMatter(e.target.value)}>
              {matters.map((m) => <option key={m.practicePantherId || m.number} value={m.number}>{m.number} — {m.title}</option>)}
            </select>
          </label>
          <div className="date-grid">
            <div className="date-tile"><span>Client</span><strong>{current.fields.clientNames}</strong></div>
            <div className="date-tile"><span>Property</span><strong>{current.fields.propertyAddress}</strong></div>
            <div className="date-tile"><span>Closing</span><strong>{current.fields.closingDate}</strong></div>
            <div className="date-tile"><span>Site</span><strong>{current.site}</strong></div>
          </div>
          <button className="btn secondary" data-testid="refresh-related-mail" disabled={busy} onClick={() => void refreshEmails()}>
            {busy ? "Loading…" : "Load related Outlook emails"}
          </button>
          {(related.length ? related : emails).map((item) => (
            <button key={item.id} className={`mail-item ${selectedEmail?.id === item.id ? "active" : ""}`} data-testid={`email-${item.id}`} onClick={() => void openEmail(item)}>
              <div className="subject">{item.subject}</div>
              <small>{item.from} · {item.received}{item.live ? "" : " · sample"}</small>
            </button>
          ))}
          {selectedEmail && (
            <div className="card">
              <div className="preview-html" dangerouslySetInnerHTML={{ __html: sanitizeHtml(selectedEmail.bodyHtml) }} />
              <button
                className="btn"
                data-testid="insert-email-into-doc"
                onClick={async () => {
                  const html = `<p><strong>${sanitizeHtml(selectedEmail.subject)}</strong></p>${sanitizeHtml(selectedEmail.bodyHtml || textToHtml(selectedEmail.bodyText))}`;
                  await onInsertHtml(html);
                  onStatus("Inserted the selected email into the Word document.");
                }}
              >
                Insert email into document
              </button>
            </div>
          )}
          <WordOutlookDraftForm
            matter={current}
            mailbox={mailbox}
            host={host}
            docHtml={docHtml}
            docText={docText}
            liveMail={liveMail}
            liveFiles={liveFiles}
            emails={emails}
            documentTitle={`${current.number}-document.docx`}
            onStatus={onStatus}
          />
        </div>
      )}

      {tool === "file" && (
        <div className="stack" data-testid="panel-file">
          <p>File the open Word document, or attachments from a related email, to {current.site}.</p>
          <div className="folder-chips">
            {SHAREPOINT_FOLDERS.map((f) => (
              <button key={f} type="button" className={`chip-btn ${folder === f ? "active" : ""}`} onClick={() => setFolder(f)}>{f}</button>
            ))}
          </div>
          <button
            className="btn"
            data-testid="file-word-document"
            disabled={busy}
            onClick={async () => {
              setBusy(true);
              try {
                const file = host === "word" ? await getWordDocumentFile() : null;
                const name = file?.name || `${current.number}-document.docx`;
                const bytes = file?.bytes ?? new TextEncoder().encode(docText);
                if (liveFiles) {
                  const saved = await uploadMatterFile({
                    matter: current,
                    folder,
                    filename: name,
                    bytes,
                    confirmDatedCopy: window.confirm(`Save ${name} to ${current.site} / ${folder}? Existing files are never overwritten.`),
                  });
                  onStatus(`Filed ${saved.name} to ${current.site} / ${folder}.`);
                } else {
                  const res = await fetch("/api/file", {
                    method: "POST",
                    headers: { "content-type": "application/json" },
                    body: JSON.stringify({
                      matterNumber: current.number,
                      folder,
                      allowDuplicateRename: true,
                      files: [{ name, sizeBytes: bytes.length, contentType: "application/vnd.openxmlformats-officedocument.wordprocessingml.document" }],
                    }),
                  });
                  const json = await res.json();
                  onStatus(json.ok ? `Sample filing only: ${name} was not written to SharePoint.` : json.message || json.error);
                }
              } catch (error) {
                onStatus(error instanceof Error ? error.message : "Filing failed.");
              } finally {
                setBusy(false);
              }
            }}
          >
            File current document
          </button>
          {selectedEmail?.attachments.map((att) => (
            <button
              key={att.id}
              className="btn secondary"
              data-testid={`file-attachment-${att.id}`}
              onClick={async () => {
                try {
                  if (liveFiles && selectedEmail.live && selectedEmail.graphId && selectedEmail.mailbox) {
                    const bytes = await downloadAttachment(selectedEmail.mailbox, selectedEmail.graphId, att.id);
                    await uploadMatterFile({
                      matter: current,
                      folder,
                      filename: att.name,
                      bytes,
                      confirmDatedCopy: window.confirm(`Save ${att.name} to ${current.site} / ${folder}? Existing files are never overwritten.`),
                    });
                    onStatus(`Filed ${att.name} to ${current.site} / ${folder}.`);
                  } else {
                    onStatus(`Sample filing only: ${att.name} was not written to SharePoint.`);
                  }
                } catch (error) {
                  onStatus(error instanceof Error ? error.message : "Could not file that attachment.");
                }
              }}
            >
              File attachment {att.name}
            </button>
          ))}
        </div>
      )}

      {WORD_TEMPLATES_ENABLED && tool === "template" && (
        <div className="stack" data-testid="panel-template">
          <label className="field">Template
            <select data-testid="template-select" value={templateId} onChange={(e) => setTemplateId(e.target.value as TemplateId)}>
              {TEMPLATE_IDS.map((t) => <option key={t} value={t}>{TEMPLATE_LABELS[t]}</option>)}
            </select>
          </label>
          <div className="preview-html" data-testid="template-preview" dangerouslySetInnerHTML={{ __html: sanitizeHtml(built.html) }} />
          <button
            className="btn"
            data-testid="template-insert"
            onClick={async () => {
              await onInsertHtml(built.html);
              onStatus("Template inserted into the Word document.");
            }}
          >
            Insert template into document
          </button>
        </div>
      )}

      {tool === "guard" && (
        <div className="stack" data-testid="panel-guard">
          <p>Check this document before creating an unsent Outlook draft. Nothing is sent automatically.</p>
          <label className="field">Draft recipient
            <input data-testid="draft-to" type="text" value={draftTo} onChange={(e) => setDraftTo(e.target.value)} />
          </label>
          <button
            className="btn"
            data-testid="guard-scan"
            onClick={() =>
              setFindings(
                scanCompose({
                  subject: `${current.number} — ${current.title}`,
                  bodyText: docText,
                  bodyHtml: docHtml,
                  to: draftTo ? [draftTo] : [],
                  cc: [],
                  attachments: [{ name: `${current.number}-document.docx`, sizeBytes: docText.length }],
                }),
              )
            }
          >
            Run pre-send check
          </button>
          {findings && findings.length === 0 && <div className="finding ok" data-testid="guard-clear">No issues found. You can create an unsent Outlook draft.</div>}
          {findings?.map((f) => (
            <div key={f.id} className={`finding ${f.severity}`} data-testid={`guard-${f.id}`}>
              <strong>{f.title}</strong>
              <div>{f.detail}</div>
            </div>
          ))}
          <button
            className="btn gold"
            data-testid="create-unsent-draft"
            disabled={busy || Boolean(findings?.some((f) => f.severity === "block"))}
            onClick={async () => {
              const scan = scanCompose({
                subject: `${current.number} — ${current.title}`,
                bodyText: docText,
                bodyHtml: docHtml,
                to: draftTo ? [draftTo] : [],
                cc: [],
                attachments: [{ name: `${current.number}-document.docx`, sizeBytes: docText.length }],
              });
              setFindings(scan);
              if (scan.some((f) => f.severity === "block")) {
                onStatus("Fix the blocked items before creating a draft.");
                return;
              }
              setBusy(true);
              try {
                const file = host === "word" ? await getWordDocumentFile() : null;
                const bytes = file?.bytes ?? new TextEncoder().encode(docHtml);
                const html = `<div style="font-family:'Times New Roman',Times,serif;font-size:11pt">${sanitizeHtml(docHtml)}${signatureHtml(mailbox)}</div>`;
                if (liveMail) {
                  const draft = await createUnsentDraft({
                    fromMailbox: MAILBOXES[mailbox].email,
                    to: draftTo ? [draftTo] : [],
                    cc: [],
                    subject: `${current.number} — ${current.title}`,
                    html,
                    attachments: [{
                      name: file?.name || `${current.number}-document.docx`,
                      contentType: "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
                      contentBytes: bytesToBase64(bytes),
                    }],
                  });
                  onStatus(draft.webLink ? `Unsent Outlook draft saved in Drafts. Nothing was sent. ${draft.webLink}` : "Unsent Outlook draft saved in Drafts. Nothing was sent.");
                } else {
                  onStatus("Sample mode: an unsent draft was prepared locally and was not sent. Sign in to Microsoft 365 to save it in Outlook Drafts.");
                }
              } catch (error) {
                onStatus(error instanceof Error ? error.message : "Could not create the draft.");
              } finally {
                setBusy(false);
              }
            }}
          >
            Create unsent Outlook draft
          </button>
        </div>
      )}
    </div>
  );
}

export async function insertIntoWordOrPreview(host: string, html: string, previewInsert: (html: string) => void): Promise<void> {
  const safe = sanitizeHtml(html);
  if (host === "word") await insertWordHtml(safe);
  previewInsert(safe);
}
