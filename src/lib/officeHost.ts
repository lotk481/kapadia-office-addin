export type HostMode = "outlook" | "word" | "browser";

export interface OfficeItemSnapshot {
  subject: string;
  bodyText: string;
  bodyHtml: string;
  from: string;
  to: string[];
  cc: string[];
  attachments: { name: string; sizeBytes: number }[];
  isCompose: boolean;
  itemId: string;
  conversationId: string;
}

declare global {
  interface Window {
    Office?: typeof Office;
    Word?: typeof Word;
  }
}

async function waitForOffice(timeoutMs = 4000): Promise<typeof Office | null> {
  const start = Date.now();
  while (Date.now() - start < timeoutMs) {
    if (typeof window.Office?.onReady === "function") return window.Office;
    await new Promise((resolve) => setTimeout(resolve, 100));
  }
  return typeof window.Office?.onReady === "function" ? window.Office : null;
}

function hostFromOffice(office: typeof Office, host: unknown): HostMode {
  if (host === office.HostType.Outlook || host === "Outlook") return "outlook";
  if (host === office.HostType.Word || host === "Word") return "word";
  return "browser";
}

export async function detectHost(): Promise<HostMode> {
  if (typeof window === "undefined") return "browser";
  const office = await waitForOffice();
  if (!office?.onReady) return "browser";
  try {
    const info = await office.onReady();
    const readyHost = info && "host" in info ? info.host : null;
    const contextHost = office.context?.host;
    const mode = hostFromOffice(office, readyHost || contextHost);
    if (mode !== "browser") return mode;
    return hostFromOffice(office, contextHost);
  } catch {
    return hostFromOffice(office, office.context?.host);
  }
}

function emails(list: Office.EmailAddressDetails[] | undefined): string[] {
  return (list ?? []).map((e) => e.emailAddress).filter(Boolean);
}

export async function readOutlookItem(): Promise<OfficeItemSnapshot | null> {
  const item = window.Office?.context?.mailbox?.item;
  if (!item) return null;
  const subject = await readMaybeAsync(item.subject);
  const bodyText = await getBody(item, "text");
  const bodyHtml = await getBody(item, "html");
  const from =
    "from" in item && item.from
      ? await readMaybeAsync(item.from as unknown as string | Office.From)
      : "";
  const to = await readRecipients(item.to);
  const cc = await readRecipients(item.cc);
  const attachments = (item.attachments ?? []).map((a) => ({
    name: a.name,
    sizeBytes: a.size ?? 0,
  }));
  const isCompose = typeof item.subject !== "string";
  const itemId = typeof item.itemId === "string" ? item.itemId : "";
  const conversationId = typeof item.conversationId === "string" ? item.conversationId : "";
  return {
    subject: typeof subject === "string" ? subject : "",
    bodyText,
    bodyHtml,
    from: typeof from === "string" ? from : (from as Office.EmailAddressDetails)?.emailAddress ?? "",
    to,
    cc,
    attachments,
    isCompose,
    itemId,
    conversationId,
  };
}

export function watchOutlookItemChanged(onChange: () => void): void {
  const mailbox = window.Office?.context?.mailbox;
  if (!mailbox?.addHandlerAsync || !window.Office?.EventType?.ItemChanged) return;
  mailbox.addHandlerAsync(window.Office.EventType.ItemChanged, () => onChange());
}

async function readMaybeAsync<T>(value: T | Office.Subject | Office.Recipients | Office.From): Promise<unknown> {
  if (value && typeof value === "object" && "getAsync" in (value as object)) {
    return new Promise((resolve) => {
      (value as Office.Subject).getAsync((result) => resolve(result.value));
    });
  }
  return value;
}

async function readRecipients(value: Office.EmailAddressDetails[] | Office.Recipients | undefined): Promise<string[]> {
  if (!value) return [];
  if (Array.isArray(value)) return emails(value);
  const got = await readMaybeAsync(value);
  return emails(got as Office.EmailAddressDetails[]);
}

function getBody(item: Office.MessageRead | Office.MessageCompose, kind: "text" | "html"): Promise<string> {
  const coercion =
    kind === "html" ? window.Office!.CoercionType.Html : window.Office!.CoercionType.Text;
  return new Promise((resolve) => {
    item.body.getAsync(coercion, (result) => resolve(String(result.value ?? "")));
  });
}

export function outlookComposeReady(): boolean {
  const item = window.Office?.context?.mailbox?.item as { addFileAttachmentFromBase64Async?: unknown } | undefined;
  return typeof item?.addFileAttachmentFromBase64Async === "function";
}

export async function attachOutlookBase64(name: string, base64: string): Promise<boolean> {
  const item = window.Office?.context?.mailbox?.item as {
    addFileAttachmentFromBase64Async?: (
      base64: string,
      attachmentName: string,
      options: { isInline: boolean },
      callback: (result: { status: Office.AsyncResultStatus | string }) => void,
    ) => void;
  } | undefined;
  if (!item?.addFileAttachmentFromBase64Async || !window.Office) return false;
  return new Promise((resolve) => {
    item.addFileAttachmentFromBase64Async!(base64, name, { isInline: false }, (result) => {
      resolve(result.status === window.Office!.AsyncResultStatus.Succeeded);
    });
  });
}

export async function insertOutlookHtml(html: string): Promise<boolean> {
  const item = window.Office?.context?.mailbox?.item;
  if (!item || typeof item.body.setSelectedDataAsync !== "function") return false;
  return new Promise((resolve) => {
    item.body.setSelectedDataAsync(html, { coercionType: window.Office!.CoercionType.Html }, (result) => {
      resolve(result.status === window.Office!.AsyncResultStatus.Succeeded);
    });
  });
}

export async function insertWordHtml(html: string): Promise<boolean> {
  if (!window.Word?.run) return false;
  await window.Word.run(async (context) => {
    const range = context.document.getSelection();
    range.insertHtml(html, window.Word.InsertLocation.replace);
    await context.sync();
  });
  return true;
}

export function openDocumentUrl(): string {
  if (typeof window === "undefined") return "";
  return window.Office?.context?.document?.url || "";
}

export async function readWordText(): Promise<string | null> {
  if (!window.Word?.run) return null;
  let text = "";
  await window.Word.run(async (context) => {
    const body = context.document.body;
    body.load("text");
    await context.sync();
    text = body.text;
  });
  return text;
}

export async function replaceWordPlaceholders(
  replacements: { token: string; value: string }[],
): Promise<boolean> {
  if (!window.Word?.run) return false;
  await window.Word.run(async (context) => {
    for (const { token, value } of replacements) {
      const results = context.document.body.search(token, { matchCase: false, matchWildcards: false });
      results.load("items");
      await context.sync();
      for (const item of results.items) {
        item.insertText(value, window.Word.InsertLocation.replace);
      }
    }
    await context.sync();
  });
  return true;
}

export async function highlightWordBlanks(): Promise<boolean> {
  if (!window.Word?.run) return false;
  await window.Word.run(async (context) => {
    const results = context.document.body.search("\\[*\\]", { matchWildcards: true });
    results.load("items");
    await context.sync();
    for (const item of results.items) {
      item.font.highlightColor = "yellow";
    }
    await context.sync();
  });
  return true;
}

export async function stripWordHighlights(): Promise<boolean> {
  if (!window.Word?.run) return false;
  await window.Word.run(async (context) => {
    context.document.body.font.highlightColor = "";
    await context.sync();
  });
  return true;
}

const MATTER_PROPERTY = "KapadiaMatterNumber";
const MATTER_TITLE_PROPERTY = "KapadiaMatterTitle";
const MATTER_PATH_PROPERTY = "KapadiaSharePointPath";
const MATTER_PP_PROPERTY = "KapadiaPracticePantherId";

export async function readWordMatterStamp(): Promise<string | null> {
  if (!window.Word?.run) return null;
  let matterNumber = "";
  await window.Word.run(async (context) => {
    const props = context.document.properties.customProperties;
    props.load("items");
    await context.sync();
    const match = props.items.find((item) => item.key === MATTER_PROPERTY);
    matterNumber = match ? String(match.value || "") : "";
  });
  return matterNumber || null;
}

export async function stampWordMatter(input: { number: string; title: string; path: string; practicePantherId: string }): Promise<void> {
  if (!window.Word?.run) return;
  await window.Word.run(async (context) => {
    const props = context.document.properties.customProperties;
    props.load("items");
    await context.sync();
    const values: Record<string, string> = {
      [MATTER_PROPERTY]: input.number,
      [MATTER_TITLE_PROPERTY]: input.title,
      [MATTER_PATH_PROPERTY]: input.path,
      [MATTER_PP_PROPERTY]: input.practicePantherId,
    };
    for (const [key, value] of Object.entries(values)) {
      const existing = props.items.find((item) => item.key === key);
      if (existing) existing.value = value;
      else props.add(key, value);
    }
    await context.sync();
  });
}

export async function getWordDocumentFile(): Promise<{ name: string; bytes: Uint8Array } | null> {
  const office = window.Office;
  if (!office?.context?.document?.getFileAsync) return null;
  return new Promise((resolve) => {
    office.context.document.getFileAsync(office.FileType.Compressed, { sliceSize: 65536 }, (result) => {
      if (result.status !== office.AsyncResultStatus.Succeeded) {
        resolve(null);
        return;
      }
      const file = result.value;
      const slices: Uint8Array[] = [];
      let index = 0;
      const readNext = () => {
        file.getSliceAsync(index, (sliceResult) => {
          if (sliceResult.status !== office.AsyncResultStatus.Succeeded) {
            file.closeAsync();
            resolve(null);
            return;
          }
          slices.push(new Uint8Array(sliceResult.value.data as ArrayBuffer | number[]));
          index += 1;
          if (index < file.sliceCount) {
            readNext();
            return;
          }
          file.closeAsync();
          const total = slices.reduce((sum, part) => sum + part.length, 0);
          const bytes = new Uint8Array(total);
          let offset = 0;
          for (const part of slices) {
            bytes.set(part, offset);
            offset += part.length;
          }
          const url = office.context.document.url || "document.docx";
          const name = decodeURIComponent(url.split("/").pop() || "document.docx") || "document.docx";
          resolve({ name: name.endsWith(".docx") ? name : `${name}.docx`, bytes });
        });
      };
      readNext();
    });
  });
}

export async function setWordWatermark(on: boolean): Promise<boolean> {
  if (!window.Word?.run) return false;
  await window.Word.run(async (context) => {
    const header = context.document.sections.getFirst().getHeader(window.Word.HeaderFooterType.primary);
    header.insertText(on ? "DRAFT" : "", window.Word.InsertLocation.replace);
    await context.sync();
  });
  return true;
}
