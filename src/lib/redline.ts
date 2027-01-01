import type { ComparisonRow } from "./types";

interface ClauseChunk {
  item: string;
  text: string;
}

export function splitClauses(text: string): ClauseChunk[] {
  const lines = text
    .replace(/\r/g, "")
    .split(/\n+/)
    .map((l) => l.trim())
    .filter(Boolean);
  const chunks: ClauseChunk[] = [];
  for (const line of lines) {
    const m = line.match(/^(\d+)[.)]\s+(.*)$/);
    if (m) {
      chunks.push({ item: m[1], text: m[2] });
    } else if (chunks.length) {
      chunks[chunks.length - 1].text += ` ${line}`;
    } else {
      chunks.push({ item: String(chunks.length + 1), text: line });
    }
  }
  return chunks;
}

function normalize(s: string): string {
  return s.toLowerCase().replace(/[^a-z0-9]+/g, " ").trim();
}

function heading(text: string): string {
  const before = text.split(/[.:]/)[0] ?? text;
  return before.slice(0, 48);
}

export function compareRiders(ours: string, theirs: string): ComparisonRow[] {
  const a = splitClauses(ours);
  const b = splitClauses(theirs);
  const used = new Set<number>();
  const rows: ComparisonRow[] = [];

  for (const left of a) {
    const idx = b.findIndex((right, i) => !used.has(i) && (right.item === left.item || heading(right.text) === heading(left.text)));
    if (idx === -1) {
      rows.push({
        item: `${left.item}. ${heading(left.text)}`,
        ourRider: left.text,
        opposingResponse: "—",
        status: "No response",
        notes: "Opposing draft omitted this item.",
      });
      continue;
    }
    used.add(idx);
    const right = b[idx];
    const same = normalize(left.text) === normalize(right.text);
    rows.push({
      item: `${left.item}. ${heading(left.text)}`,
      ourRider: left.text,
      opposingResponse: right.text,
      status: same ? "Agreed" : "Modified",
      notes: same ? "Language matches." : "Opposing counsel changed this paragraph. Review before responding.",
    });
  }

  b.forEach((right, i) => {
    if (used.has(i)) return;
    rows.push({
      item: `${right.item}. ${heading(right.text)}`,
      ourRider: "—",
      opposingResponse: right.text,
      status: "New from opposing",
      notes: "This item appears only in the opposing draft.",
    });
  });

  return rows;
}

export function comparisonTableHtml(rows: ComparisonRow[]): string {
  const body = rows
    .map(
      (r) => `<tr>
<td style="border:1px solid #1F305d;padding:6px;vertical-align:top">${esc(r.item)}</td>
<td style="border:1px solid #1F305d;padding:6px;vertical-align:top">${esc(r.ourRider)}</td>
<td style="border:1px solid #1F305d;padding:6px;vertical-align:top">${esc(r.opposingResponse)}</td>
<td style="border:1px solid #1F305d;padding:6px;vertical-align:top"><strong>${esc(r.status)}</strong><br>${esc(r.notes)}</td>
</tr>`,
    )
    .join("");
  return `<table style="border-collapse:collapse;width:100%;font-family:'Times New Roman',Times,serif;font-size:11pt;color:#1a1a1a">
<thead>
<tr>
<th style="border:1px solid #1F305d;padding:6px;background:#1F305d;color:#fff;text-align:left">Item/Section</th>
<th style="border:1px solid #1F305d;padding:6px;background:#1F305d;color:#fff;text-align:left">Our Rider</th>
<th style="border:1px solid #1F305d;padding:6px;background:#1F305d;color:#fff;text-align:left">Opposing Response</th>
<th style="border:1px solid #1F305d;padding:6px;background:#1F305d;color:#fff;text-align:left">Status/Notes</th>
</tr>
</thead>
<tbody>${body}</tbody>
</table>`;
}

function esc(value: string): string {
  return value.replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;");
}
