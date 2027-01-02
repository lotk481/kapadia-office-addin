"use client";

import { useEffect, useState } from "react";
import { runFolderAssistant } from "@/lib/folderAssistant";
import { assistantStamp, fileNameFromUrl, looksLikeSharePointOrOneDrive } from "@/lib/folderLink";
import { liveSharePointMatters, matterForFolder } from "@/lib/folderMatter";
import { folderUrlForDocument } from "@/lib/graphFolder";
import {
  createFolderFile,
  currentDocumentUrl,
  listDriveChildren,
  readDriveFileText,
  resolveDriveItem,
  resolveOptionalDriveItem,
  type DriveEntry,
} from "@/lib/graphFolder";
import { loadReferenceSources, type ReferenceSource } from "@/lib/referenceSources";
import type { Matter } from "@/lib/types";
import { FolderPicker } from "@/components/FolderPicker";

export const FOLDER_ASSISTANT_SIGN_IN = "Sign in to use the Folder assistant";

function plainPaneError(error: unknown, fallback: string): string {
  const message = error instanceof Error ? error.message : fallback;
  if (/failed to fetch|networkerror|load failed/i.test(message)) {
    return "SharePoint could not be reached. Check the connection and try again.";
  }
  if (/401|not signed in|interaction_required|login/i.test(message)) return FOLDER_ASSISTANT_SIGN_IN;
  return message || fallback;
}

export function FolderAssistantPanel({
  matters,
  liveFiles,
  onSignIn,
  onStatus,
}: {
  matters: Matter[];
  liveFiles: boolean;
  onSignIn: () => void;
  onStatus: (status: string) => void;
}) {
  const [link, setLink] = useState("");
  const [instruction, setInstruction] = useState("Write a summary plus a list of blanks and missing facts");
  const [entries, setEntries] = useState<DriveEntry[]>([]);
  const [selected, setSelected] = useState<DriveEntry | null>(null);
  const [sources, setSources] = useState<ReferenceSource[]>([]);
  const [busy, setBusy] = useState(false);
  const [result, setResult] = useState("");
  const [resultTone, setResultTone] = useState<"ok" | "warn" | "error">("ok");
  const [resultUrl, setResultUrl] = useState("");
  const [folderPath, setFolderPath] = useState("");
  const [documentName, setDocumentName] = useState("");
  const [pickerOpen, setPickerOpen] = useState(false);
  const [pickedFolder, setPickedFolder] = useState<{ driveId: string; folderId: string } | null>(null);

  const liveMatters = liveFiles ? liveSharePointMatters(matters) : matters;
  const folderMatter = matterForFolder(folderPath || link, liveMatters);

  useEffect(() => {
    void loadReferenceSources().then(setSources);
    let tries = 0;
    const timer = window.setInterval(() => {
      const current = currentDocumentUrl();
      tries += 1;
      if (current) {
        setDocumentName(fileNameFromUrl(current));
        const folder = folderUrlForDocument(current) || current;
        setLink(folder);
        setFolderPath(folder);
        window.clearInterval(timer);
      } else if (tries >= 20) {
        window.clearInterval(timer);
      }
    }, 250);
    return () => window.clearInterval(timer);
  }, []);

  async function browse(target = link) {
    setBusy(true);
    setResult("");
    setResultTone("ok");
    setResultUrl("");
    onStatus("");
    try {
      if (!looksLikeSharePointOrOneDrive(target)) throw new Error("Paste a SharePoint or OneDrive link, or use the open document’s folder.");
      if (!liveFiles) {
        setEntries([]);
        setSelected(null);
        setResult(FOLDER_ASSISTANT_SIGN_IN);
        setResultTone("error");
        onStatus(FOLDER_ASSISTANT_SIGN_IN);
        return;
      }
      const item = await resolveDriveItem(target);
      const folder = item.folder ? item : await resolveDriveItem(item.parentUrl);
      const children = await listDriveChildren(folder.driveId, folder.id);
      setEntries(children);
      const preferred = item.folder ? children.find((child) => !child.folder) ?? null : item;
      setSelected(preferred);
      const opened = folder.webUrl || target;
      setLink(opened);
      setFolderPath(opened);
      const matched = matterForFolder(opened, liveSharePointMatters(matters));
      onStatus(`Opened ${folder.name}. ${matched.note}`);
    } catch (error) {
      const message = plainPaneError(error, "Could not open that folder.");
      setResult(message);
      setResultTone("error");
      onStatus(message);
    } finally {
      setBusy(false);
    }
  }

  async function run() {
    if (!selected || selected.folder) {
      setResult("Choose a file in the folder first.");
      setResultTone("error");
      return;
    }
    setBusy(true);
    setResult("");
    setResultTone("ok");
    setResultUrl("");
    onStatus("");
    try {
      const stamp = assistantStamp();
      const pathForMatter = folderPath || link || selected.webUrl;
      const matched = matterForFolder(pathForMatter, liveFiles ? liveSharePointMatters(matters) : matters);
      let targetText = `${selected.name}\n[CLIENT NAME]\n[PROPERTY ADDRESS]\n[PURCHASE PRICE]`;
      let folderFiles = entries.filter((entry) => !entry.folder && entry.id !== selected.id).map((entry) => ({
        name: entry.name,
        text: entry.name,
      }));
      if (liveFiles && selected.driveId !== "sample") {
        targetText = await readDriveFileText(selected.driveId, selected.id, selected.name);
        folderFiles = [];
        for (const entry of entries.filter((item) => !item.folder && item.id !== selected.id).slice(0, 8)) {
          try {
            folderFiles.push({ name: entry.name, text: await readDriveFileText(entry.driveId, entry.id, entry.name) });
          } catch {
            folderFiles.push({ name: entry.name, text: "" });
          }
        }
        for (const source of sources.filter((item) => item.url && item.kind === "sharepoint-folder")) {
          try {
            const folder = await resolveOptionalDriveItem(source.url);
            if (!folder) continue;
            const children = await listDriveChildren(folder.driveId, folder.id);
            for (const child of children.filter((item) => !item.folder).slice(0, 4)) {
              folderFiles.push({ name: `${source.label}: ${child.name}`, text: await readDriveFileText(child.driveId, child.id, child.name) });
            }
          } catch {
            /* A missing reference folder does not stop the chosen folder. */
          }
        }
      }
      const output = await runFolderAssistant({
        instruction,
        targetName: selected.name,
        targetText,
        folderFiles,
        matter: matched.matter,
        folderPath: pathForMatter,
        stamp,
      });
      if (!liveFiles) {
        setResult(FOLDER_ASSISTANT_SIGN_IN);
        setResultTone("error");
        onStatus(FOLDER_ASSISTANT_SIGN_IN);
        return;
      }
      const folder = pickedFolder ? null : await resolveDriveItem(link);
      const folderItem = pickedFolder
        ? { driveId: pickedFolder.driveId, id: pickedFolder.folderId }
        : folder!.folder ? folder! : await resolveDriveItem(folder!.parentUrl);
      const saved = await createFolderFile({
        driveId: folderItem.driveId,
        folderId: folderItem.id,
        filename: output.outputName,
        bytes: output.bytes,
      });
      setResult(`${matched.note} ${output.summary} Saved new file ${saved.name}. The original file was not changed.`);
      setResultTone(output.warning ? "warn" : "ok");
      setResultUrl(saved.webUrl || "");
      onStatus(output.warning ? output.summary : `Saved ${saved.name}.`);
    } catch (error) {
      const message = plainPaneError(error, "The assistant could not finish.");
      setResult(message);
      setResultTone("error");
      onStatus(message);
    } finally {
      setBusy(false);
    }
  }

  return (
    <section className="flow-section" data-testid="folder-assistant">
      <h2>Folder assistant</h2>
      <p className="muted">Pick a folder or file, then say what to do. The assistant writes a new file and does not change the original.</p>
      {!liveFiles && (
        <div className="finding block" data-testid="assistant-signin" role="alert">
          {FOLDER_ASSISTANT_SIGN_IN}
          <div className="row" style={{ marginTop: 8 }}>
            <button className="btn" data-testid="assistant-signin-button" type="button" onClick={onSignIn}>Sign in</button>
          </div>
        </div>
      )}
      <label className="field">Folder or file link
        <input data-testid="assistant-link" type="text" value={link} onChange={(e) => { setLink(e.target.value); setFolderPath(e.target.value); }} placeholder="Paste a SharePoint or OneDrive link" />
      </label>
      <div className="row">
        <button className="btn secondary" data-testid="assistant-current-folder" type="button" onClick={() => {
          const current = currentDocumentUrl();
          const folder = folderUrlForDocument(current);
          if (!folder) {
            setResult("The open document is not saved in SharePoint or OneDrive yet.");
            setResultTone("error");
            return;
          }
          setLink(folder);
          setFolderPath(folder);
          void browse(folder);
        }}>Use this document’s folder</button>
        <button className="btn secondary" data-testid="assistant-browse" type="button" disabled={busy} onClick={() => void browse()}>
          {busy ? "Opening…" : "Browse"}
        </button>
        <button className="btn secondary" data-testid="assistant-choose-folder" type="button" onClick={() => setPickerOpen((open) => !open)}>
          Choose folder
        </button>
      </div>
      {pickerOpen && (
        <FolderPicker
          liveFiles={liveFiles}
          startUrl={folderPath || link}
          onError={(message) => {
            setResult(message);
            setResultTone("error");
          }}
          onSelect={(folder) => {
            setPickerOpen(false);
            setPickedFolder({ driveId: folder.driveId, folderId: folder.folderId });
            setLink(folder.webUrl || link);
            setFolderPath(folder.path);
            if (liveFiles && folder.driveId !== "sample") {
              void listDriveChildren(folder.driveId, folder.folderId).then((children) => {
                setEntries(children);
                setSelected(children.find((child) => !child.folder) ?? null);
                setResult(`Selected ${folder.path}.`);
                setResultTone("ok");
              }).catch((error) => {
                setResult(error instanceof Error ? error.message : "Could not list that folder.");
                setResultTone("error");
              });
            } else {
              setResult(`Selected ${folder.path}.`);
              setResultTone("ok");
            }
          }}
        />
      )}
      {entries.length > 0 && (
        <label className="field">File
          <select data-testid="assistant-file" value={selected?.id || ""} onChange={(e) => setSelected(entries.find((entry) => entry.id === e.target.value) ?? null)}>
            {entries.filter((entry) => !entry.folder).map((entry) => <option key={entry.id} value={entry.id}>{entry.name}</option>)}
          </select>
        </label>
      )}
      <label className="field">Instruction
        <textarea data-testid="assistant-instruction" value={instruction} onChange={(e) => setInstruction(e.target.value)} />
      </label>
      <button className="btn" data-testid="assistant-run" type="button" disabled={busy} onClick={() => void run()}>
        {busy ? "Working…" : "Run on this file"}
      </button>
      {result && (
        <div className={resultTone === "error" ? "finding block" : resultTone === "warn" ? "finding warn" : "finding ok"} data-testid="assistant-result" role={resultTone === "ok" ? undefined : "alert"}>
          {result}
          {resultUrl && <> <a href={resultUrl} target="_blank" rel="noreferrer">Open new file</a></>}
        </div>
      )}
      <details>
        <summary>Reference sources</summary>
        {sources.map((source) => <div key={source.id} className="muted">{source.label}</div>)}
        <div className="muted" data-testid="assistant-matter-source">
          {folderMatter.matter
            ? `Matter folder: ${folderMatter.matter.site} / ${folderMatter.matter.folderName}`
            : folderMatter.note}
        </div>
      </details>
      <p className="muted" data-testid="assistant-current-file">Current file: {selected?.name || documentName || "None selected"}</p>
    </section>
  );
}
