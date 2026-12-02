#!/usr/bin/env node
/**
 * Zero-dependency deterministic bundler producing self-contained `dist/app.html`
 * compliant with Antigravity MCP Apps strict `default-src 'none'` CSP.
 */

import fs from "node:fs";
import path from "node:path";
import { fileURLToPath } from "node:url";

const __dirname = path.dirname(fileURLToPath(import.meta.url));
const rootDir = path.resolve(__dirname, "..");
const webDir = path.join(rootDir, "src", "web");
const outDir = path.join(rootDir, "dist");

const moduleOrder = [
  "bridge.js",
  "zip.js",
  "parsers/docx.js",
  "parsers/xlsx.js",
  "parsers/pptx.js",
  "parsers/pdf.js",
  "main.js"
];

function stripEsmSyntax(code) {
  return code
    .replace(/^\s*import\s+[\s\S]*?from\s+["'][^"']+["'];?\s*$/gm, "")
    .replace(/^\s*export\s+(async\s+function|function|class|const|let)\s+/gm, "$1 ");
}

const css = fs.readFileSync(path.join(webDir, "styles.css"), "utf8");
const jsParts = moduleOrder.map((rel) => {
  const full = path.join(webDir, rel);
  return `/* === ${rel} === */\n` + stripEsmSyntax(fs.readFileSync(full, "utf8"));
});

const template = fs.readFileSync(path.join(webDir, "app.html"), "utf8");
const bundledJs = `(() => {\n"use strict";\n${jsParts.join("\n\n")}\n})();`;

const finalHtml = template
  .replace(
    /<link\s+rel="stylesheet"\s+href="\.\/styles\.css"\s*\/?>/,
    () => `<style>\n${css}\n</style>`
  )
  .replace(
    /<script\s+type="module"\s+src="\.\/main\.js"><\/script>/,
    () => `<script>\n${bundledJs}\n</script>`
  );

fs.mkdirSync(outDir, { recursive: true });
const outFile = path.join(outDir, "app.html");
fs.writeFileSync(outFile, finalHtml, "utf8");
console.log(`Built ${outFile} (${(Buffer.byteLength(finalHtml, "utf8") / 1024).toFixed(1)} KB)`);
