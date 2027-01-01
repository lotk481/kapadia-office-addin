import { outlookManifest, wordManifest } from "../src/lib/manifests.ts";
import { writeFileSync } from "node:fs";
const o = process.argv[2] ?? "https://lotk481.github.io/kapadia-office-addin";
const dir = process.argv[3] ?? "out";
writeFileSync(dir + "/manifest-outlook.xml", outlookManifest(o));
writeFileSync(dir + "/manifest-word.xml", wordManifest(o));
