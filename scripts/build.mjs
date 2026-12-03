#!/usr/bin/env node
/**
 * Zero-dependency bundler & Release packager for Antigravity Office Preview.
 *
 * Usage:
 *   node scripts/build.mjs                                # builds dist/app.html
 *   node scripts/build.mjs --release                      # builds dist/app.html + ../office-preview-vX.Y.Z.zip
 *   node scripts/build.mjs --release --out-dir ./release  # outputs zip into ./release
 */

import fs from "node:fs";
import path from "node:path";
import vm from "node:vm";
import zlib from "node:zlib";
import { fileURLToPath } from "node:url";

const __dirname = path.dirname(fileURLToPath(import.meta.url));
const rootDir = path.resolve(__dirname, "..");
const webDir = path.join(rootDir, "src", "web");
const distDir = path.join(rootDir, "dist");

const MODULES = [
  "bridge.js",
  "zip.js",
  "parsers/docx.js",
  "parsers/xlsx.js",
  "parsers/pptx.js",
  "parsers/pdf.js",
  "annotator.js",
  "parsers/native.js",
  "main.js"
];

function resolveModuleId(fromRel, spec) {
  const cleanFrom = fromRel.replace(/\\/g, "/");
  const baseDir = cleanFrom.includes("/")
    ? cleanFrom.slice(0, cleanFrom.lastIndexOf("/"))
    : "";
  const joined = path.posix.normalize(baseDir ? `${baseDir}/${spec}` : spec);
  return joined.replace(/^\.\//, "");
}

function transformModuleToCommonJs(relPath, source) {
  const lines = source.split(/\r?\n/);
  const out = [];
  const exportsList = [];

  for (let i = 0; i < lines.length; i++) {
    let line = lines[i];

    // Multi-line or single-line import ... from "...";
    if (/^\s*import\s+/.test(line)) {
      let stmt = line;
      while (!/;\s*$/.test(stmt) && i + 1 < lines.length) {
        i++;
        stmt += " " + lines[i].trim();
      }
      const m = stmt.match(/^\s*import\s+\{([^}]+)\}\s+from\s+["']([^"']+)["']\s*;?\s*$/);
      if (m) {
        const specifiers = m[1]
          .split(",")
          .map((s) => s.trim())
          .filter(Boolean)
          .map((s) => s.replace(/\s+as\s+/g, ": "))
          .join(", ");
        const depId = resolveModuleId(relPath, m[2]);
        out.push(`const { ${specifiers} } = __require(${JSON.stringify(depId)});`);
        continue;
      }
      throw new Error(`Unsupported import syntax in ${relPath}: ${stmt}`);
    }

    const fnExport = line.match(/^\s*export\s+(async\s+)?function\s+([A-Za-z0-9_$]+)\s*\(/);
    if (fnExport) {
      exportsList.push(fnExport[2]);
      out.push(line.replace(/^\s*export\s+/, ""));
      continue;
    }

    const clsExport = line.match(/^\s*export\s+class\s+([A-Za-z0-9_$]+)/);
    if (clsExport) {
      exportsList.push(clsExport[1]);
      out.push(line.replace(/^\s*export\s+/, ""));
      continue;
    }

    const varExport = line.match(/^\s*export\s+(const|let)\s+([A-Za-z0-9_$]+)/);
    if (varExport) {
      exportsList.push(varExport[2]);
      out.push(line.replace(/^\s*export\s+/, ""));
      continue;
    }

    out.push(line);
  }

  for (const name of exportsList) {
    out.push(`exports.${name} = ${name};`);
  }
  return out.join("\n");
}

function buildAppHtml() {
  const css = fs.readFileSync(path.join(webDir, "styles.css"), "utf8");
  const template = fs.readFileSync(path.join(webDir, "app.html"), "utf8");

  const moduleBodies = MODULES.map((rel) => {
    const raw = fs.readFileSync(path.join(webDir, rel), "utf8");
    const cjs = transformModuleToCommonJs(rel, raw);
    return `__define(${JSON.stringify(rel)}, function(exports) {\n${cjs}\n});`;
  });

  const bundledJs = [
    "(() => {",
    '"use strict";',
    "const __modules = Object.create(null);",
    "const __cache = Object.create(null);",
    "function __define(id, factory) { __modules[id] = factory; }",
    "function __require(id) {",
    "  if (__cache[id]) return __cache[id];",
    "  if (!__modules[id]) throw new Error('Missing module: ' + id);",
    "  const mod = { exports: {} };",
    "  __cache[id] = mod.exports;",
    "  __modules[id](mod.exports);",
    "  return mod.exports;",
    "}",
    ...moduleBodies,
    '__require("main.js");',
    "})();"
  ].join("\n\n");

  // Validate syntax at build time
  new vm.Script(bundledJs, { filename: "dist/app.bundle.js" });

  const finalHtml = template
    .replace(
      /<link\s+rel="stylesheet"\s+href="\.\/styles\.css"\s*\/?>/,
      () => `<style>\n${css}\n</style>`
    )
    .replace(
      /<script\s+type="module"\s+src="\.\/main\.js"><\/script>/,
      () => `<script>\n${bundledJs}\n</script>`
    );

  if (/<script[^>]+src=/i.test(finalHtml) || /<link[^>]+rel="stylesheet"/i.test(finalHtml)) {
    throw new Error("CSP check failed: dist/app.html contains external script or stylesheet tags.");
  }

  fs.mkdirSync(distDir, { recursive: true });
  const outFile = path.join(distDir, "app.html");
  fs.writeFileSync(outFile, finalHtml, "utf8");
  console.log(`Built ${outFile} (${(Buffer.byteLength(finalHtml, "utf8") / 1024).toFixed(1)} KB)`);
  return outFile;
}

// Pure-Node ZIP builder (CRC32 + deflate-raw) for clean GitHub Release packaging
const CRC_TABLE = (() => {
  const tbl = new Uint32Array(256);
  for (let n = 0; n < 256; n++) {
    let c = n;
    for (let k = 0; k < 8; k++) {
      c = c & 1 ? 0xedb88320 ^ (c >>> 1) : c >>> 1;
    }
    tbl[n] = c >>> 0;
  }
  return tbl;
})();

function crc32(buf) {
  let c = 0xffffffff;
  for (let i = 0; i < buf.length; i++) {
    c = CRC_TABLE[(c ^ buf[i]) & 0xff] ^ (c >>> 8);
  }
  return (c ^ 0xffffffff) >>> 0;
}

function toDosTimeDate(date) {
  const year = Math.max(1980, date.getFullYear());
  const dosTime =
    ((date.getHours() & 0x1f) << 11) |
    ((date.getMinutes() & 0x3f) << 5) |
    ((date.getSeconds() >> 1) & 0x1f);
  const dosDate =
    (((year - 1980) & 0x7f) << 9) |
    (((date.getMonth() + 1) & 0x0f) << 5) |
    (date.getDate() & 0x1f);
  return { dosTime, dosDate };
}

function createZipBuffer(entries) {
  const localParts = [];
  const centralParts = [];
  let offset = 0;

  for (const entry of entries) {
    const nameBuf = Buffer.from(entry.name, "utf8");
    const rawBuf = entry.data;
    const compBuf = zlib.deflateRawSync(rawBuf, { level: 9 });
    const useDeflate = compBuf.length < rawBuf.length;
    const payload = useDeflate ? compBuf : rawBuf;
    const method = useDeflate ? 8 : 0;
    const crc = crc32(rawBuf);
    const { dosTime, dosDate } = toDosTimeDate(entry.mtime || new Date());
    const extAttrs = entry.executable ? (0o100755 << 16) >>> 0 : (0o100644 << 16) >>> 0;

    const lfh = Buffer.alloc(30);
    lfh.writeUInt32LE(0x04034b50, 0);
    lfh.writeUInt16LE(20, 4);
    lfh.writeUInt16LE(0x0800, 6); // UTF-8 filename flag
    lfh.writeUInt16LE(method, 8);
    lfh.writeUInt16LE(dosTime, 10);
    lfh.writeUInt16LE(dosDate, 12);
    lfh.writeUInt32LE(crc, 14);
    lfh.writeUInt32LE(payload.length, 18);
    lfh.writeUInt32LE(rawBuf.length, 22);
    lfh.writeUInt16LE(nameBuf.length, 26);
    lfh.writeUInt16LE(0, 28);

    localParts.push(lfh, nameBuf, payload);

    const cdh = Buffer.alloc(46);
    cdh.writeUInt32LE(0x02014b50, 0);
    cdh.writeUInt16LE((3 << 8) | 20, 4); // Unix + version 2.0
    cdh.writeUInt16LE(20, 6);
    cdh.writeUInt16LE(0x0800, 8);
    cdh.writeUInt16LE(method, 10);
    cdh.writeUInt16LE(dosTime, 12);
    cdh.writeUInt16LE(dosDate, 14);
    cdh.writeUInt32LE(crc, 16);
    cdh.writeUInt32LE(payload.length, 20);
    cdh.writeUInt32LE(rawBuf.length, 24);
    cdh.writeUInt16LE(nameBuf.length, 28);
    cdh.writeUInt16LE(0, 30);
    cdh.writeUInt16LE(0, 32);
    cdh.writeUInt16LE(0, 34);
    cdh.writeUInt16LE(0, 36);
    cdh.writeUInt32LE(extAttrs, 38);
    cdh.writeUInt32LE(offset, 42);

    centralParts.push(cdh, nameBuf);
    offset += lfh.length + nameBuf.length + payload.length;
  }

  const centralBuf = Buffer.concat(centralParts);
  const eocd = Buffer.alloc(22);
  eocd.writeUInt32LE(0x06054b50, 0);
  eocd.writeUInt16LE(0, 4);
  eocd.writeUInt16LE(0, 6);
  eocd.writeUInt16LE(entries.length, 8);
  eocd.writeUInt16LE(entries.length, 10);
  eocd.writeUInt32LE(centralBuf.length, 12);
  eocd.writeUInt32LE(offset, 16);
  eocd.writeUInt16LE(0, 20);

  return Buffer.concat([...localParts, centralBuf, eocd]);
}

function buildReleaseZip(outDirArg) {
  const manifest = JSON.parse(fs.readFileSync(path.join(rootDir, "plugin.json"), "utf8"));
  const version = manifest.version || "1.0.0";
  const runtimeFiles = [
    "plugin.json",
    "mcp_config.json",
    "install.cmd",
    "LICENSE",
    "README.md",
    "README.zh-CN.md",
    "assets/logo.svg",
    "dist/app.html",
    "rules/AGENTS.md",
    "skills/office-preview/SKILL.md",
    "scripts/mcp-server.mjs",
    "scripts/native-renderer.mjs",
    "scripts/install.sh"
  ];

  const entries = runtimeFiles.map((rel) => {
    const abs = path.join(rootDir, rel);
    const stat = fs.statSync(abs);
    return {
      name: `office-preview/${rel}`,
      data: fs.readFileSync(abs),
      mtime: stat.mtime,
      executable: rel.endsWith(".sh") || rel.endsWith(".mjs")
    };
  });

  const outDir = outDirArg ? path.resolve(rootDir, outDirArg) : path.dirname(rootDir);
  fs.mkdirSync(outDir, { recursive: true });
  const zipPath = path.join(outDir, `office-preview-v${version}.zip`);
  const zipBuf = createZipBuffer(entries);
  fs.writeFileSync(zipPath, zipBuf);
  console.log(`Packaged Release ZIP: ${zipPath} (${(zipBuf.length / 1024).toFixed(1)} KB, ${entries.length} files)`);
  return zipPath;
}

const args = process.argv.slice(2);
const wantRelease = args.includes("--release");
const outDirIdx = args.indexOf("--out-dir");
const outDirArg = outDirIdx >= 0 ? args[outDirIdx + 1] : "";

buildAppHtml();
if (wantRelease) {
  buildReleaseZip(outDirArg);
}
