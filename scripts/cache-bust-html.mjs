import { readdirSync, readFileSync, statSync, writeFileSync } from "node:fs";
import path from "node:path";

const root = process.argv[2] ?? "out";
const version = process.argv[3] ?? "1.3.1";

function walk(dir) {
  for (const name of readdirSync(dir)) {
    const full = path.join(dir, name);
    if (statSync(full).isDirectory()) walk(full);
    else if (name.endsWith(".html")) bust(full);
  }
}

function bust(file) {
  let html = readFileSync(file, "utf8");
  if (!html.includes("Cache-Control")) {
    html = html.replace(
      "<head>",
      '<head><meta http-equiv="Cache-Control" content="no-cache, no-store, must-revalidate"/><meta http-equiv="Pragma" content="no-cache"/><meta http-equiv="Expires" content="0"/>',
    );
  }
  html = html.replace(/\b(src|href)="([^"]+\.(?:js|css))"/g, (match, attr, url) => {
    if (url.includes("?") || url.startsWith("http")) return match;
    return `${attr}="${url}?v=${version}"`;
  });
  writeFileSync(file, html);
}

walk(root);
console.log(`Cache-busted HTML in ${root} with v=${version}`);
