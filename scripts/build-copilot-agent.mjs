import { copyFileSync, mkdirSync, readFileSync, writeFileSync } from "node:fs";
import { execFileSync } from "node:child_process";
import path from "node:path";

const root = path.resolve(path.dirname(new URL(import.meta.url).pathname), "..");
const source = path.join(root, "copilot");
const staging = path.join(root, "out", "copilot-agent");
const zipPath = path.join(root, "out", "kapadia-copilot-agent.zip");

mkdirSync(staging, { recursive: true });
for (const file of ["manifest.json", "declarativeAgent.json", "instructions.txt"]) {
  copyFileSync(path.join(source, file), path.join(staging, file));
}
execFileSync("python3", [path.join(root, "scripts", "make-copilot-icons.py")]);
copyFileSync(path.join(source, "color.png"), path.join(staging, "color.png"));
copyFileSync(path.join(source, "outline.png"), path.join(staging, "outline.png"));

JSON.parse(readFileSync(path.join(staging, "manifest.json"), "utf8"));
JSON.parse(readFileSync(path.join(staging, "declarativeAgent.json"), "utf8"));

execFileSync("zip", ["-qr", zipPath, "manifest.json", "declarativeAgent.json", "instructions.txt", "color.png", "outline.png"], { cwd: staging });
writeFileSync(path.join(root, "out", "copilot-agent-built.txt"), zipPath);
console.log(zipPath);
