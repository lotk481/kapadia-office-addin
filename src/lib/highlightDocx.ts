import JSZip from "jszip";

const ILLEGAL_XML = /[\u0000-\u0008\u000B\u000C\u000E-\u001F\uFFFE\uFFFF]/;

export function xmlSafeText(value: string): string {
  return value
    .replace(ILLEGAL_XML, "")
    .replace(/&/g, "&amp;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;")
    .replace(/"/g, "&quot;");
}

export function assertWellFormedXml(xml: string): void {
  if (ILLEGAL_XML.test(xml)) {
    throw new Error("The generated document XML contains characters that are not valid in XML.");
  }
  const stack: string[] = [];
  const tag = /<\/?([A-Za-z_][\w:.-]*)\b[^>]*\/?>/g;
  let cursor = 0;
  let match: RegExpExecArray | null;
  const source = xml.replace(/<\?xml[\s\S]*?\?>/, "");
  while ((match = tag.exec(source))) {
    const between = source.slice(cursor, match.index);
    if (between.includes("<") || between.includes(">")) {
      throw new Error("The generated document XML is not well-formed.");
    }
    const raw = match[0];
    const name = match[1];
    if (raw.startsWith("</")) {
      const open = stack.pop();
      if (open !== name) throw new Error("The generated document XML is not well-formed.");
    } else if (!raw.endsWith("/>")) {
      stack.push(name);
    }
    cursor = match.index + raw.length;
  }
  const tail = source.slice(cursor);
  if (stack.length || tail.includes("<") || tail.includes(">")) {
    throw new Error("The generated document XML is not well-formed.");
  }
}

export async function validateDocx(bytes: Uint8Array): Promise<void> {
  const zip = await JSZip.loadAsync(bytes);
  const xml = await zip.file("word/document.xml")?.async("string");
  if (!xml) throw new Error("The generated document is missing word/document.xml.");
  if (!zip.file("[Content_Types].xml") || !zip.file("_rels/.rels")) {
    throw new Error("The generated document is missing required Word package parts.");
  }
  assertWellFormedXml(xml);
}

export async function buildHighlightedDocx(paragraphs: { text: string; highlight: boolean }[]): Promise<Uint8Array> {
  const body = paragraphs
    .map((paragraph) => {
      const highlight = paragraph.highlight ? "<w:highlight w:val=\"yellow\"/>" : "";
      return `<w:p><w:r><w:rPr><w:rFonts w:ascii="Times New Roman" w:hAnsi="Times New Roman"/><w:sz w:val="22"/>${highlight}</w:rPr><w:t xml:space="preserve">${xmlSafeText(paragraph.text)}</w:t></w:r></w:p>`;
    })
    .join("");
  const zip = new JSZip();
  zip.file(
    "[Content_Types].xml",
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>`,
  );
  zip.file(
    "_rels/.rels",
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>`,
  );
  const documentXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body>${body}<w:sectPr/></w:body></w:document>`;
  assertWellFormedXml(documentXml);
  zip.file("word/document.xml", documentXml);
  const bytes = await zip.generateAsync({ type: "uint8array" });
  await validateDocx(bytes);
  return bytes;
}
