import { PDFDocument, StandardFonts, rgb, degrees } from "pdf-lib";

export async function buildMatterPdf(opts: {
  title: string;
  body: string;
  watermark: boolean;
}): Promise<Uint8Array> {
  const pdf = await PDFDocument.create();
  const font = await pdf.embedFont(StandardFonts.TimesRoman);
  const bold = await pdf.embedFont(StandardFonts.TimesRomanBold);
  const pageSize: [number, number] = [612, 792];
  const margin = 72;
  const size = 11;
  const lineHeight = 16;
  const maxWidth = pageSize[0] - margin * 2;
  const paragraphs = opts.body.replace(/\r/g, "").split(/\n/);
  let page = pdf.addPage(pageSize);
  let y = pageSize[1] - margin;

  const drawWatermark = () => {
    if (!opts.watermark) return;
    page.drawText("DRAFT", {
      x: 160,
      y: 360,
      size: 72,
      font: bold,
      color: rgb(0.75, 0.75, 0.78),
      rotate: degrees(45),
      opacity: 0.35,
    });
  };

  drawWatermark();
  page.drawText(opts.title, { x: margin, y, size: 14, font: bold, color: rgb(0.12, 0.19, 0.36) });
  y -= 28;

  const wrap = (text: string) => {
    const words = text.split(/\s+/);
    const lines: string[] = [];
    let current = "";
    for (const word of words) {
      const trial = current ? `${current} ${word}` : word;
      if (font.widthOfTextAtSize(trial, size) > maxWidth) {
        if (current) lines.push(current);
        current = word;
      } else {
        current = trial;
      }
    }
    if (current) lines.push(current);
    return lines.length ? lines : [""];
  };

  for (const para of paragraphs) {
    for (const line of wrap(para)) {
      if (y < margin) {
        page = pdf.addPage(pageSize);
        y = pageSize[1] - margin;
        drawWatermark();
      }
      page.drawText(line, { x: margin, y, size, font, color: rgb(0.1, 0.1, 0.1) });
      y -= lineHeight;
    }
    y -= 6;
  }

  return pdf.save();
}
