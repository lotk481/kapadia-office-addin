# Kapadia Law Office Add-in

Unified Microsoft 365 add-in for Law Offices of Tejas S. Kapadia, PC. The same web app runs as an Outlook task pane, a Word task pane, and a browser Live Preview.

## What it does

Outlook:

1. Matter Context Sidebar
2. One-Click Filing and Attachment Saver
3. Smart Template and Draft Builder
4. Pre-Send Guardrail Check

Word:

5. Firm Clause and Rider Library
6. Live Matter Field Filler
7. One-Click Finalize and Publish to SharePoint
8. Rider Redline-to-Table Helper

In Word, the Outlook tools also work with the open document: matter context and related emails, insert email content, file the document or attachments, insert templates, check the document, and create an unsent Outlook draft with the document attached. Drafts are never sent automatically. Reading mail does not change read/unread state.

Open the app in a normal browser to use Live Preview. Sample matters are labeled as sample data.

## Local run

```bash
npm install
npm run dev
```

Then open `http://localhost:3000/kapadia-office-addin/`.

```bash
npm test
npm run typecheck
npm run build
```

## Microsoft 365 data

This static site uses the firm’s existing public Entra app registrations and Microsoft sign-in. No client secret is stored in the repository.

- Email Search app: mail read and unsent drafts
- Find & Attach app: SharePoint sites and Case Milestones

PracticePanther API credentials are still pending. Until PracticePanther is connected, PracticePanther fields stay labeled as sample data. Matter info prefers the SharePoint Case Milestones list after Microsoft 365 sign-in.

An Entra admin must add `https://lotk481.github.io/kapadia-office-addin/` as a redirect URI on both app registrations and grant the extra Mail.ReadWrite permission used only to save unsent drafts.

## Deploy to Microsoft 365

1. Open the **Deploy to M365** tab and download `manifest-outlook.xml` and `manifest-word.xml`.
2. In Microsoft 365 Admin Center, go to Settings → Integrated apps → Upload custom apps.
3. Upload each manifest and assign it to `tejas@kapadialaw.com`, `support@kapadialaw.com`, and `attorney@kapadialaw.com`.
4. Restart Outlook and Word. Kapadia Law shows Matter, File, Templates, and Pre-Send on the ribbon.
5. If an add-in is under More apps, right-click it and choose Pin. An add-in cannot pin itself or pin another firm app.

## Folder assistant

Word and Outlook include a Folder assistant. Paste a SharePoint or OneDrive link, or use the open Word document’s folder. The assistant reads the chosen file and the other files in that folder, then writes a new highlighted `.docx` in the same folder. It never overwrites, deletes, moves, or renames the original. Output file names do not contain colons.

Reference sources are listed in `public/reference-sources.json`: RealEstateFiles templates, the Case Milestones list, the RealEstateFiles site, and the current matter folder.

The Microsoft 365 Copilot package is built with `node scripts/build-copilot-agent.mjs` and written to `out/kapadia-copilot-agent.zip`. The declarative agent uses the signed-in user’s SharePoint and OneDrive access. Creating a file from Copilot chat needs the write action to be available to that agent; the Word and Outlook pane is what writes the new file today. A Microsoft 365 Copilot license is required to use the declarative agent.

Admin steps for this feature:

1. On the Find & Attach app registration (`4c433d00-61a0-4368-ae1e-e1c2b50f3cab`), add delegated `Files.ReadWrite.All` in addition to `Sites.Read.All` and `Sites.ReadWrite.All`, then grant consent.
2. Keep the existing SPA redirect URI `https://lotk481.github.io/kapadia-office-addin/`.
3. Upload the `1.3.0.0` Word and Outlook manifests in Integrated Apps. Do not change the add-in IDs.
4. To use the Copilot agent, upload `kapadia-copilot-agent.zip` in the Microsoft 365 admin center or Teams admin center, and assign it to users who have a Microsoft 365 Copilot license.

## Sample matters

Demo matters use fictional parties and `example.com` addresses, including matters `4811` and `4790`. They are labeled as sample data.
