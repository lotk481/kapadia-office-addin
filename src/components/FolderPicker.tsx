"use client";

import { useEffect, useState } from "react";
import { crumbPath, pushCrumb, sideBySideUrl, upCrumb, type FolderCrumb } from "@/lib/folderNav";
import { getDriveParent, listDriveChildren, listLibraryRoot, resolveDriveItem, type DriveEntry } from "@/lib/graphFolder";
import { FIRM_SITES, type FirmSiteName } from "@/lib/firmConfig";

export type PickedFolder = { driveId: string; folderId: string; path: string; webUrl: string };

export function openSideBySide(webUrl: string): void {
  if (!webUrl) throw new Error("That file has no web address to open.");
  const platform = window.Office?.context?.platform;
  const desktop = platform === window.Office?.PlatformType?.PC || platform === window.Office?.PlatformType?.Mac;
  const target = sideBySideUrl(webUrl, Boolean(desktop));
  const width = Math.max(640, Math.floor(window.screen.availWidth / 2));
  const height = window.screen.availHeight;
  if (!desktop && window.Office?.context?.ui?.openBrowserWindow) {
    window.Office.context.ui.openBrowserWindow(target);
    return;
  }
  const opened = window.open(target, "_blank", `noopener,width=${width},height=${height},left=${width}`);
  if (!opened) throw new Error("The browser blocked the second window. Allow pop-ups for this add-in.");
}

export function FolderPicker({
  liveFiles,
  startUrl,
  onSelect,
  onError,
}: {
  liveFiles: boolean;
  startUrl: string;
  onSelect: (folder: PickedFolder) => void;
  onError: (message: string) => void;
}) {
  const [site, setSite] = useState<FirmSiteName>("RealEstateFiles");
  const [crumbs, setCrumbs] = useState<FolderCrumb[]>([]);
  const [entries, setEntries] = useState<DriveEntry[]>([]);
  const [busy, setBusy] = useState(false);

  async function show(next: FolderCrumb[]) {
    const current = next[next.length - 1];
    if (!current) return;
    setBusy(true);
    try {
      const children = liveFiles
        ? await listDriveChildren(current.driveId, current.id)
        : [
            { id: "sample-seller", name: "Seller Docs", folder: true, webUrl: "", driveId: "sample" },
            { id: "sample-deed", name: "Deed.docx", folder: false, webUrl: "https://example.test/Deed.docx", driveId: "sample" },
          ];
      setCrumbs(next);
      setEntries(children);
    } catch (error) {
      onError(error instanceof Error ? error.message : "Could not open that folder.");
    } finally {
      setBusy(false);
    }
  }

  async function openLibrary(nextSite: FirmSiteName) {
    setSite(nextSite);
    setBusy(true);
    try {
      if (!liveFiles) {
        await show([{ id: "sample-root", name: nextSite, driveId: "sample" }]);
        return;
      }
      const root = await listLibraryRoot(nextSite);
      await show([{ id: root.rootId, name: root.name, driveId: root.driveId }]);
    } catch (error) {
      onError(error instanceof Error ? error.message : `Could not open ${nextSite}.`);
      setBusy(false);
    }
  }

  useEffect(() => {
    void (async () => {
      if (liveFiles && startUrl) {
        try {
          const item = await resolveDriveItem(startUrl);
          const folder = item.folder ? item : await resolveDriveItem(item.parentUrl);
          await show([{ id: folder.id, name: folder.name, driveId: folder.driveId }]);
          return;
        } catch (error) {
          onError(error instanceof Error ? error.message : "Could not open the matter folder.");
        }
      }
      await openLibrary(site);
    })();
    // Start once from the matter folder or the library root.
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [liveFiles, startUrl]);

  const current = crumbs[crumbs.length - 1];

  return (
    <div className="stack" data-testid="folder-picker">
      <label className="field">Library
        <select data-testid="folder-library" value={site} onChange={(event) => void openLibrary(event.target.value as FirmSiteName)}>
          {FIRM_SITES.map((item) => <option key={item.name} value={item.name}>{item.name}</option>)}
        </select>
      </label>
      <p className="muted" data-testid="folder-breadcrumbs">
        {crumbs.length === 0 && "Library"}
        {crumbs.map((crumb, index) => (
          <span key={`${crumb.driveId}-${crumb.id}`}>
            {index > 0 && " / "}
            <button
              type="button"
              className="chip-btn"
              data-testid={`folder-crumb-${index}`}
              onClick={() => void show(crumbs.slice(0, index + 1))}
            >
              {crumb.name}
            </button>
          </span>
        ))}
      </p>
      <div className="row">
        <button className="btn secondary" data-testid="folder-up" type="button" disabled={busy || crumbs.length < 2} onClick={() => {
          const parent = upCrumb(crumbs);
          if (parent.length !== crumbs.length) void show(parent);
          else if (current && liveFiles) {
            void getDriveParent(current.driveId, current.id).then((item) => {
              if (!item) {
                onError("This is already the top of the library.");
                return;
              }
              void show([{ id: item.id, name: site, driveId: item.driveId }]);
            }).catch((error) => onError(error instanceof Error ? error.message : "Could not move up."));
          }
        }}>Up</button>
        <button className="btn" data-testid="folder-select" type="button" disabled={!current} onClick={() => {
          if (!current) return;
          onSelect({ driveId: current.driveId, folderId: current.id, path: crumbPath(crumbs), webUrl: "" });
        }}>Select this folder</button>
      </div>
      {entries.filter((entry) => entry.folder).map((entry) => (
        <button key={entry.id} type="button" className="mail-item" data-testid={`folder-child-${entry.name}`} onClick={() => void show(pushCrumb(crumbs, { id: entry.id, name: entry.name, driveId: entry.driveId }))}>
          {entry.name}
        </button>
      ))}
      {entries.filter((entry) => !entry.folder).map((entry) => (
        <div key={entry.id} className="row" data-testid={`folder-file-${entry.name}`}>
          <span>{entry.name}</span>
          <button className="btn secondary" type="button" title="Word for the web opens a second window to place side by side." onClick={() => {
            try {
              openSideBySide(entry.webUrl);
            } catch (error) {
              onError(error instanceof Error ? error.message : "Could not open that document.");
            }
          }}>Open side by side</button>
          <button className="btn secondary" type="button" title="Word for the web opens a second window to place side by side." onClick={() => {
            try {
              openSideBySide(entry.webUrl);
            } catch (error) {
              onError(error instanceof Error ? error.message : "Could not open that document.");
            }
          }}>Compare with...</button>
        </div>
      ))}
      {busy && <p className="muted">Opening folder…</p>}
    </div>
  );
}
