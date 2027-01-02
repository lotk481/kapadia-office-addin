"use client";

import { useEffect, useState } from "react";
import { WordOutlookDraftForm } from "@/components/SharePointAttach";
import { getWordDocumentFile, stampWordMatter } from "@/lib/officeHost";
import { uploadMatterFile } from "@/lib/graphLive";
import { SHAREPOINT_FOLDERS, type MailboxId, type Matter, type SampleEmail, type SharePointFolder } from "@/lib/types";
import { FolderAssistantPanel } from "@/components/FolderAssistantPanel";
import { MatterSearch } from "@/components/MatterSearch";
import { FolderPicker } from "@/components/FolderPicker";
import { createFolderFile } from "@/lib/graphFolder";

type SaveRecord = { name: string; folder: string; path: string; url: string; at: string };

function historyKey(matterNumber: string): string {
  return `kapadia.saves.${matterNumber}`;
}

function readHistory(matterNumber: string): SaveRecord[] {
  if (typeof localStorage === "undefined") return [];
  try {
    return JSON.parse(localStorage.getItem(historyKey(matterNumber)) || "[]") as SaveRecord[];
  } catch {
    return [];
  }
}

export function WordMatterFlow({
  matter,
  matters,
  emails,
  mailbox,
  host,
  docHtml,
  docText,
  liveMail,
  liveFiles,
  sharePointReady,
  onSignIn,
  onPickMatter,
  onClearMatter,
  detectReason,
  onStatus,
}: {
  matter: Matter;
  matters: Matter[];
  emails: SampleEmail[];
  mailbox: MailboxId;
  host: string;
  docHtml: string;
  docText: string;
  liveMail: boolean;
  liveFiles: boolean;
  sharePointReady: boolean;
  onSignIn: () => void;
  onPickMatter: (number: string) => void;
  onClearMatter: () => void;
  detectReason: string;
  onStatus: (status: string) => void;
}) {
  const [folder, setFolder] = useState<SharePointFolder>("2. Drafts");
  const [pickedFolder, setPickedFolder] = useState<{ driveId: string; folderId: string; path: string } | null>(null);
  const [pickerError, setPickerError] = useState("");
  const [busy, setBusy] = useState(false);
  const [saved, setSaved] = useState<SaveRecord | null>(null);
  const [history, setHistory] = useState<SaveRecord[]>([]);
  const clients = matter.contacts.filter((contact) => contact.role === "client");
  const realtors = matter.fields.realtors && matter.fields.realtors !== "N/A"
    ? matter.fields.realtors
    : matter.contacts.filter((contact) => contact.role === "realtor").map((contact) => contact.name || contact.email).join(", ") || "N/A";
  const lender = matter.fields.lender && matter.fields.lender !== "N/A"
    ? matter.fields.lender
    : matter.contacts.find((contact) => contact.role === "lender")?.name || "N/A";

  useEffect(() => {
    setHistory(readHistory(matter.number));
    setSaved(null);
  }, [matter.number]);

  return (
    <div className="stack word-flow" data-testid="word-matter-flow">
      <section className="flow-section" data-testid="section-matter">
        <h2>Matter</h2>
        <MatterSearch
          matters={matters}
          selectedNumber={matter.number}
          reason={detectReason}
          onPick={onPickMatter}
          onClear={onClearMatter}
        />
        <label className="field">This document belongs to
          <select data-testid="matter-select" value={matter.number} onChange={(e) => onPickMatter(e.target.value)}>
            {!matter.number && <option value="">No live matter selected</option>}
            {matters.map((item) => (
              <option key={item.number} value={item.number}>{item.number} — {item.title}</option>
            ))}
          </select>
        </label>
        {liveFiles && matter.source !== "sharepoint" && <p className="muted">Live matter list is still loading. Sample records are hidden.</p>}
        {!liveFiles && matter.source !== "sharepoint" && <p className="muted">Sample matter — not a live firm file.</p>}
        {liveFiles && !matter.number && <p className="muted">No live matter is selected yet.</p>}
      </section>

      <section className="flow-section" data-testid="section-matter-info">
        <h2>Matter Info</h2>
        <p className="matter-summary"><strong>{matter.fields.clientNames}</strong><br />{matter.fields.propertyAddress}</p>
        <p className="muted">{matter.status} · Closing {matter.fields.closingDate}</p>
        <details>
          <summary>More matter details</summary>
          <dl className="matter-info">
            <dt>Client emails</dt><dd>{clients.map((contact) => contact.email).filter(Boolean).join(", ") || "None on the SharePoint list"}</dd>
            <dt>Attorney review</dt><dd>{matter.dates.arConcluded || "N/A"}</dd>
            <dt>Inspection</dt><dd>{matter.dates.inspections || "N/A"}</dd>
            <dt>Mortgage commitment</dt><dd>{matter.dates.mortgageCommitment || "N/A"}</dd>
            <dt>Title company</dt><dd>{matter.fields.titleCompany}</dd>
            <dt>Lender</dt><dd>{lender}</dd>
            <dt>Other attorney</dt><dd>{matter.fields.opposingCounsel}</dd>
            <dt>Realtors</dt><dd>{realtors}</dd>
          </dl>
        </details>
      </section>

      <section className="flow-section" data-testid="section-save-matter">
        <h2>Save to Matter</h2>
        <p className="muted">{matter.site} · {folder}. Existing files are not overwritten.</p>
        <FolderPicker
          liveFiles={liveFiles}
          startUrl={matter.sharePointUrl}
          onError={setPickerError}
          onSelect={(next) => {
            setPickedFolder(next);
            setPickerError("");
            onStatus(`Save folder: ${next.path}`);
          }}
        />
        {pickerError && <p className="finding block" data-testid="save-folder-error" role="alert">{pickerError}</p>}
        {pickedFolder && <p className="muted">Selected folder: {pickedFolder.path}</p>}
        <div className="folder-chips">
          {SHAREPOINT_FOLDERS.map((name) => (
            <button key={name} type="button" className={`chip-btn ${folder === name ? "active" : ""}`} onClick={() => setFolder(name)}>{name}</button>
          ))}
        </div>
        <button
          className="btn"
          data-testid="save-to-matter"
          disabled={busy}
          onClick={async () => {
            setBusy(true);
            try {
              const file = host === "word" ? await getWordDocumentFile() : null;
              const name = file?.name || `${matter.number}-document.docx`;
              const bytes = file?.bytes ?? new TextEncoder().encode(docText || docHtml);
              const path = `${matter.site} / ${matter.folderName} / ${folder}`;
              if (host === "word") {
                await stampWordMatter({
                  number: matter.number,
                  title: matter.title,
                  path,
                  practicePantherId: matter.practicePantherId,
                });
              }
              if (!liveFiles) {
                const message = `Sample mode: ${name} was not written to SharePoint.`;
                onStatus(message);
                return;
              }
              let savedFile;
              try {
                savedFile = pickedFolder && pickedFolder.driveId !== "sample"
                  ? await createFolderFile({ driveId: pickedFolder.driveId, folderId: pickedFolder.folderId, filename: name, bytes })
                  : await uploadMatterFile({
                  matter,
                  folder,
                  filename: name,
                  bytes,
                  confirmDatedCopy: false,
                });
              } catch (error) {
                const message = error instanceof Error ? error.message : "";
                if (!/already in this SharePoint folder/i.test(message)) throw error;
                const proceed = window.confirm(`${name} is already in this folder. Save a new dated copy? The existing file will not be overwritten.`);
                if (!proceed) throw error;
                savedFile = await uploadMatterFile({
                  matter,
                  folder,
                  filename: name,
                  bytes,
                  confirmDatedCopy: true,
                });
              }
              const record: SaveRecord = {
                name: savedFile.name,
                folder,
                path: `${path} / ${savedFile.name}`,
                url: savedFile.webUrl || matter.sharePointUrl,
                at: new Date().toLocaleString(),
              };
              const next = [record, ...readHistory(matter.number)].slice(0, 8);
              localStorage.setItem(historyKey(matter.number), JSON.stringify(next));
              setHistory(next);
              setSaved(record);
              onStatus(`Saved ${savedFile.name} to ${record.path}.`);
            } catch (error) {
              onStatus(error instanceof Error ? error.message : "Could not save the document.");
            } finally {
              setBusy(false);
            }
          }}
        >
          {busy ? "Saving…" : "Save to this matter"}
        </button>
        {saved && (
          <div className="finding ok" data-testid="save-to-matter-result">
            Saved to {saved.path}.{" "}
            <a href={saved.url} target="_blank" rel="noreferrer">Open in SharePoint</a>
          </div>
        )}
        {history.length > 0 && (
          <div data-testid="save-history">
            <h3>Recent saves</h3>
            {history.map((item) => (
              <div key={`${item.at}-${item.name}`} className="muted">
                {item.at}: <a href={item.url} target="_blank" rel="noreferrer">{item.name}</a> · {item.folder}
              </div>
            ))}
          </div>
        )}
      </section>

      <FolderAssistantPanel matters={matters} liveFiles={sharePointReady} onSignIn={onSignIn} onStatus={onStatus} />

      <section className="flow-section" data-testid="section-outlook-draft">
        <h2>Outlook Draft</h2>
        <WordOutlookDraftForm
          matter={matter}
          mailbox={mailbox}
          host={host}
          docHtml={docHtml}
          docText={docText}
          liveMail={liveMail}
          liveFiles={liveFiles}
          emails={emails}
          documentTitle={`${matter.number}-document.docx`}
          onStatus={onStatus}
        />
      </section>
    </div>
  );
}
