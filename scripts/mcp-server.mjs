#!/usr/bin/env node
/**
 * Antigravity Office & Document Preview — Zero-Dependency Node.js MCP Server
 *
 * Implements Model Context Protocol (stdio JSON-RPC 2.0) + MCP Apps (SEP-1865)
 * plus Google Antigravity `file`, `aux_pane`, and `global` UI entrypoints.
 */

import fs from "node:fs";
import path from "node:path";
import os from "node:os";
import zlib from "node:zlib";
import readline from "node:readline";
import { fileURLToPath, pathToFileURL } from "node:url";
import {
  prepareNativeDocument,
  renderNativePages,
  prewarmNativeDocument,
  openInNativeApp,
  saveAnnotationSnapshot,
  readAnnotationResource,
  shutdownNativeWorker,
  cleanupLegacyCache,
  cleanupSessionStorage
} from "./native-renderer.mjs";

const __filename = fileURLToPath(import.meta.url);
const __dirname = path.dirname(__filename);
const PLUGIN_ROOT = path.resolve(__dirname, "..");

const APP_URI = "ui://office-preview/app.html";
const APP_MIME = "text/html;profile=mcp-app";
const SUPPORTED_EXTS = new Set([".docx", ".xlsx", ".csv", ".tsv", ".pptx", ".pdf"]);
const VIEWER_EXTS = [".docx", ".xlsx", ".csv", ".tsv", ".pptx"];
const DEFAULT_CHUNK_BYTES = 512 * 1024;
const MAX_CHUNK_BYTES = 700 * 1024;

function resolveDataDir() {
  const argv = process.argv.slice(2);
  for (let i = 0; i < argv.length; i++) {
    const arg = argv[i];
    if (arg.startsWith("--data-dir=")) {
      const val = arg.slice("--data-dir=".length).trim();
      if (val) return val;
    } else if (arg === "--data-dir" && argv[i + 1]) {
      const val = argv[i + 1].trim();
      if (val) return val;
    }
  }
  return (
    process.env.OFFICE_PREVIEW_DATA_DIR ||
    process.env.PLUGIN_DATA ||
    path.join(os.homedir(), ".gemini", "config", "plugin-data", "office-preview")
  );
}

const dataDir = resolveDataDir();
cleanupLegacyCache(dataDir);

function normalizeInputPath(rawPath) {
  if (!rawPath || typeof rawPath !== "string") return "";
  let p = rawPath.trim();
  if (p.startsWith("file://")) {
    try {
      p = fileURLToPath(p);
    } catch {
      p = decodeURIComponent(p.replace(/^file:\/\/\/?/, ""));
      if (process.platform === "win32" && /^\/[a-zA-Z]:/.test(p)) {
        p = p.slice(1);
      }
    }
  }
  if (p === "~") {
    p = os.homedir();
  } else if (p.startsWith("~/") || p.startsWith("~\\")) {
    p = path.join(os.homedir(), p.slice(2));
  }
  return path.resolve(p);
}

function toFileUri(absPath) {
  try {
    return pathToFileURL(absPath).href;
  } catch {
    const normalized = absPath.replace(/\\/g, "/");
    return normalized.startsWith("/")
      ? `file://${encodeURI(normalized)}`
      : `file:///${encodeURI(normalized)}`;
  }
}

function detectFormat(filePath) {
  const ext = path.extname(filePath).toLowerCase();
  switch (ext) {
    case ".docx":
      return "docx";
    case ".xlsx":
      return "xlsx";
    case ".csv":
    case ".tsv":
      return "csv";
    case ".pptx":
      return "pptx";
    case ".pdf":
      return "pdf";
    default:
      return "unknown";
  }
}

function assertSupportedFile(absPath) {
  const ext = path.extname(absPath).toLowerCase();
  if (ext === ".xls") {
    throw new Error(
      "Legacy binary .xls (Excel 97-2003) is not supported. Please save the workbook as .xlsx or .csv."
    );
  }
  const format = detectFormat(absPath);
  if (format === "unknown") {
    throw new Error(
      `Unsupported file extension "${ext}". Supported: .docx, .xlsx, .csv, .tsv, .pptx, .pdf`
    );
  }
  return format;
}

function ensureStateFile() {
  try {
    fs.mkdirSync(dataDir, { recursive: true });
  } catch {
    // Ignore read-only sandbox errors
  }
  return path.join(dataDir, "state.json");
}

function readState() {
  const stateFile = ensureStateFile();
  try {
    if (fs.existsSync(stateFile)) {
      const parsed = JSON.parse(fs.readFileSync(stateFile, "utf8"));
      return {
        recentFiles: Array.isArray(parsed.recentFiles) ? parsed.recentFiles : [],
        knownRoots: Array.isArray(parsed.knownRoots) ? parsed.knownRoots : [],
        preferences:
          parsed.preferences && typeof parsed.preferences === "object"
            ? {
                paperMode:
                  typeof parsed.preferences.paperMode === "boolean"
                    ? parsed.preferences.paperMode
                    : true,
                zoom:
                  typeof parsed.preferences.zoom === "number"
                    ? parsed.preferences.zoom
                    : 100,
                viewMode:
                  parsed.preferences.viewMode === "native" ||
                  parsed.preferences.viewMode === "web"
                    ? parsed.preferences.viewMode
                    : "auto",
                linkClickAction:
                  parsed.preferences.linkClickAction === "local_app"
                    ? "local_app"
                    : "preview"
              }
            : { paperMode: true, zoom: 100, viewMode: "auto", linkClickAction: "preview" }
      };
    }
  } catch {
    // Fallback to defaults
  }
  return {
    recentFiles: [],
    knownRoots: [],
    preferences: { paperMode: true, zoom: 100, viewMode: "auto", linkClickAction: "preview" }
  };
}

function writeState(nextState) {
  const stateFile = ensureStateFile();
  const payload = JSON.stringify(nextState, null, 2);
  const tmpFile = `${stateFile}.tmp`;
  try {
    fs.writeFileSync(tmpFile, payload, "utf8");
    fs.renameSync(tmpFile, stateFile);
  } catch {
    try {
      if (fs.existsSync(tmpFile)) fs.unlinkSync(tmpFile);
    } catch {
      // Ignore temp cleanup error
    }
    try {
      fs.writeFileSync(stateFile, payload, "utf8");
    } catch {
      // Best-effort persistence
    }
  }
}

function rememberRoot(dirOrFilePath, isDir = false) {
  if (!dirOrFilePath) return;
  const dirPath = isDir ? dirOrFilePath : path.dirname(dirOrFilePath);
  if (!dirPath) return;
  const state = readState();
  state.knownRoots = [
    dirPath,
    ...state.knownRoots.filter((item) => item !== dirPath)
  ].slice(0, 20);
  writeState(state);
}

function recordRecentFile(absPath, stat) {
  const state = readState();
  const dirPath = path.dirname(absPath);
  const entry = {
    path: absPath,
    uri: toFileUri(absPath),
    name: path.basename(absPath),
    format: detectFormat(absPath),
    size: stat.size,
    mtimeMs: Math.round(stat.mtimeMs),
    openedAt: new Date().toISOString()
  };
  state.recentFiles = [
    entry,
    ...state.recentFiles.filter((item) => item.path !== absPath)
  ].slice(0, 20);
  state.knownRoots = [
    dirPath,
    ...state.knownRoots.filter((item) => item !== dirPath)
  ].slice(0, 20);
  writeState(state);
  return state;
}

function locateLocalFileByName(rawName) {
  let clean = path.basename(String(rawName || "").trim());
  if (!clean) return [];
  if (clean.includes("%")) {
    try {
      clean = path.basename(decodeURIComponent(clean));
    } catch {
      // Keep original clean name
    }
  }
  const ext = path.extname(clean).toLowerCase();
  if (!SUPPORTED_EXTS.has(ext)) {
    throw new Error(`Unsupported or non-Office filename: ${clean}`);
  }

  const targetLower = clean.toLowerCase();
  const state = readState();
  const seen = new Set();
  const matches = [];
  const deadline = Date.now() + 1800;

  function addMatch(absPath, st) {
    const resolved = path.resolve(absPath);
    const key = process.platform === "win32" ? resolved.toLowerCase() : resolved;
    if (seen.has(key)) return;
    seen.add(key);
    matches.push({
      path: resolved,
      uri: toFileUri(resolved),
      name: path.basename(resolved),
      dir: path.dirname(resolved),
      format: detectFormat(resolved),
      size: st.size,
      mtimeMs: Math.round(st.mtimeMs)
    });
  }

  // 1. Check recentFiles first (< 1 ms)
  for (const rf of state.recentFiles) {
    if (rf?.path && path.basename(rf.path).toLowerCase() === targetLower) {
      try {
        const st = fs.statSync(rf.path);
        if (st.isFile()) addMatch(rf.path, st);
      } catch {
        // Ignore stale recent entry
      }
    }
  }

  const skipDirs = new Set([
    "Windows",
    "Program Files",
    "Program Files (x86)",
    "ProgramData",
    "$Recycle.Bin",
    "System Volume Information",
    "AppData",
    "Recovery",
    "PerfLogs",
    "WindowsApps",
    "WpSystem",
    "WUDownloadCache",
    "node_modules",
    ".git",
    ".hg",
    ".svn",
    "__pycache__",
    ".venv",
    "venv"
  ]);

  function scanDir(dir, depth, maxDepth) {
    if (Date.now() > deadline || matches.length >= 10) return;
    let entries;
    try {
      entries = fs.readdirSync(dir, { withFileTypes: true });
    } catch {
      return;
    }
    for (const entry of entries) {
      if (Date.now() > deadline || matches.length >= 10) break;
      if (entry.name.startsWith("~$") || entry.name.startsWith(".")) continue;
      if (entry.isFile() && entry.name.toLowerCase() === targetLower) {
        const fullPath = path.join(dir, entry.name);
        try {
          const st = fs.statSync(fullPath);
          if (st.isFile()) addMatch(fullPath, st);
        } catch {
          // Ignore inaccessible file
        }
      } else if (entry.isDirectory() && depth < maxDepth && !skipDirs.has(entry.name)) {
        scanDir(path.join(dir, entry.name), depth + 1, maxDepth);
      }
    }
  }

  // 2. Check cached knownRoots (depth 2)
  for (const root of state.knownRoots) {
    if (Date.now() > deadline || matches.length >= 10) break;
    if (root && fs.existsSync(root)) scanDir(root, 0, 2);
  }

  // 3. Check common user directories (depth 3)
  const home = os.homedir();
  const userDirs = [
    path.join(home, "Desktop"),
    path.join(home, "Documents"),
    path.join(home, "Downloads")
  ];
  if (process.platform !== "win32") userDirs.push(home);
  for (const dir of userDirs) {
    if (Date.now() > deadline || matches.length >= 10) break;
    if (fs.existsSync(dir)) scanDir(dir, 0, 3);
  }

  // 4. On Windows, check shallow drive roots C:\..Z:\ (depth 2)
  if (process.platform === "win32" && Date.now() <= deadline && matches.length < 10) {
    for (let code = 67; code <= 90; code++) {
      if (Date.now() > deadline || matches.length >= 10) break;
      const drv = `${String.fromCharCode(code)}:\\`;
      try {
        if (fs.existsSync(drv)) scanDir(drv, 0, 2);
      } catch {
        // Ignore unmounted drive
      }
    }
  }

  matches.sort((a, b) => b.mtimeMs - a.mtimeMs);
  if (matches.length > 0) {
    rememberRoot(matches[0].path);
  }
  return matches;
}

function scanOfficeFiles(rootDir, maxDepth = 4, limit = 120) {
  const results = [];
  const ignoredDirs = new Set([
    "node_modules",
    ".git",
    ".hg",
    ".svn",
    "dist",
    "build",
    "__pycache__",
    ".venv",
    "venv"
  ]);

  function walk(dir, depth) {
    if (depth > maxDepth || results.length >= limit) return;
    let entries;
    try {
      entries = fs.readdirSync(dir, { withFileTypes: true });
    } catch {
      return;
    }
    for (const entry of entries) {
      if (results.length >= limit) break;
      if (entry.name.startsWith("~$") || entry.name.startsWith(".")) continue;
      const fullPath = path.join(dir, entry.name);
      if (entry.isDirectory()) {
        if (!ignoredDirs.has(entry.name)) {
          walk(fullPath, depth + 1);
        }
      } else if (entry.isFile()) {
        const ext = path.extname(entry.name).toLowerCase();
        if (SUPPORTED_EXTS.has(ext)) {
          try {
            const st = fs.statSync(fullPath);
            results.push({
              path: fullPath,
              uri: toFileUri(fullPath),
              name: entry.name,
              format: detectFormat(fullPath),
              size: st.size,
              mtimeMs: Math.round(st.mtimeMs)
            });
          } catch {
            // Skip inaccessible file
          }
        }
      }
    }
  }

  if (rootDir && fs.existsSync(rootDir)) {
    walk(rootDir, 0);
  }
  results.sort((a, b) => b.mtimeMs - a.mtimeMs);
  return results;
}

function readZipEntries(buffer) {
  const entries = new Map();
  let eocdOffset = -1;
  const minPos = Math.max(0, buffer.length - 65557);
  for (let i = buffer.length - 22; i >= minPos; i--) {
    if (buffer.readUInt32LE(i) === 0x06054b50) {
      eocdOffset = i;
      break;
    }
  }
  if (eocdOffset < 0) {
    throw new Error("Invalid OOXML/ZIP archive (EOCD signature not found).");
  }
  const cdCount = buffer.readUInt16LE(eocdOffset + 10);
  const cdOffset = buffer.readUInt32LE(eocdOffset + 16);
  let ptr = cdOffset;
  for (let idx = 0; idx < cdCount && ptr + 46 <= buffer.length; idx++) {
    if (buffer.readUInt32LE(ptr) !== 0x02014b50) break;
    const method = buffer.readUInt16LE(ptr + 10);
    const compSize = buffer.readUInt32LE(ptr + 20);
    const nameLen = buffer.readUInt16LE(ptr + 28);
    const extraLen = buffer.readUInt16LE(ptr + 30);
    const commentLen = buffer.readUInt16LE(ptr + 32);
    const localHeaderOffset = buffer.readUInt32LE(ptr + 42);
    const entryName = buffer
      .subarray(ptr + 46, ptr + 46 + nameLen)
      .toString("utf8")
      .replace(/^\/+/, "");
    ptr += 46 + nameLen + extraLen + commentLen;

    if (localHeaderOffset + 30 > buffer.length) continue;
    const lfNameLen = buffer.readUInt16LE(localHeaderOffset + 26);
    const lfExtraLen = buffer.readUInt16LE(localHeaderOffset + 28);
    const dataStart = localHeaderOffset + 30 + lfNameLen + lfExtraLen;
    if (dataStart + compSize > buffer.length) continue;
    const rawSlice = buffer.subarray(dataStart, dataStart + compSize);
    entries.set(entryName, { method, rawSlice });
  }
  return {
    has: (name) => entries.has(name.replace(/^\/+/, "")),
    keys: () => Array.from(entries.keys()),
    readText: (name) => {
      const item = entries.get(name.replace(/^\/+/, ""));
      if (!item) return null;
      if (item.method === 0) return item.rawSlice.toString("utf8");
      if (item.method === 8) {
        return zlib.inflateRawSync(item.rawSlice).toString("utf8");
      }
      return null;
    }
  };
}

function decodeXmlEntities(str) {
  return str
    .replace(/&#x([0-9a-fA-F]+);/g, (full, hex) => {
      const cp = parseInt(hex, 16);
      return cp >= 0 && cp <= 0x10ffff ? String.fromCodePoint(cp) : full;
    })
    .replace(/&#(\d+);/g, (full, dec) => {
      const cp = parseInt(dec, 10);
      return cp >= 0 && cp <= 0x10ffff ? String.fromCodePoint(cp) : full;
    })
    .replace(/&lt;/g, "<")
    .replace(/&gt;/g, ">")
    .replace(/&quot;/g, '"')
    .replace(/&apos;/g, "'")
    .replace(/&amp;/g, "&");
}

function getXmlAttr(attrs, name) {
  const m = attrs.match(new RegExp(`(?:^|\\s)${name}=(["'])([\\s\\S]*?)\\1`));
  return m ? m[2] : null;
}

function resolveRelTarget(baseXmlPath, target) {
  if (!target) return "";
  if (target.startsWith("/")) return target.slice(1);
  const parts = baseXmlPath.split("/");
  parts.pop();
  for (const seg of target.split("/")) {
    if (!seg || seg === ".") continue;
    if (seg === "..") parts.pop();
    else parts.push(seg);
  }
  return parts.join("/");
}

function parseRelsMap(relsXml, baseXmlPath) {
  const map = new Map();
  if (!relsXml) return map;
  const relRegex = /<Relationship\b([^>]*?)\/?\s*>/g;
  let m;
  while ((m = relRegex.exec(relsXml)) !== null) {
    const attrs = m[1];
    const id = getXmlAttr(attrs, "Id");
    const tgt = getXmlAttr(attrs, "Target");
    const type = getXmlAttr(attrs, "Type") || "";
    if (id && tgt) {
      map.set(id, {
        target: resolveRelTarget(baseXmlPath, decodeXmlEntities(tgt)),
        type
      });
    }
  }
  return map;
}

function parseCsvRows(text, delimiter = ",", maxRows = 6) {
  const rows = [];
  let row = [];
  let field = "";
  let inQuotes = false;

  for (let i = 0; i < text.length; i++) {
    const ch = text[i];
    if (inQuotes) {
      if (ch === '"') {
        if (text[i + 1] === '"') {
          field += '"';
          i++;
        } else {
          inQuotes = false;
        }
      } else {
        field += ch;
      }
    } else if (ch === '"') {
      inQuotes = true;
    } else if (ch === delimiter) {
      row.push(field);
      field = "";
    } else if (ch === "\n") {
      row.push(field);
      if (row.some((c) => c.length > 0)) rows.push(row);
      row = [];
      field = "";
      if (rows.length >= maxRows && maxRows > 0) {
        // Count remaining non-empty lines quickly
        const rest = text.slice(i + 1);
        const extraCount = rest.split(/\r?\n/).filter((l) => l.trim().length > 0).length;
        return { previewRows: rows, totalRows: rows.length + extraCount };
      }
    } else if (ch !== "\r") {
      field += ch;
    }
  }
  if (field.length > 0 || row.length > 0) {
    row.push(field);
    if (row.some((c) => c.length > 0)) rows.push(row);
  }
  return { previewRows: rows, totalRows: rows.length };
}

function colLettersToIndex(letters) {
  let col = 0;
  for (let i = 0; i < letters.length; i++) {
    col = col * 26 + (letters.toUpperCase().charCodeAt(i) - 64);
  }
  return col - 1;
}

function extractOutlineSummary(absPath) {
  const format = assertSupportedFile(absPath);
  const stat = fs.statSync(absPath);

  if (format === "csv") {
    const text = fs.readFileSync(absPath, "utf8").replace(/^\uFEFF/, "");
    const sep = absPath.toLowerCase().endsWith(".tsv") ? "\t" : ",";
    const { previewRows, totalRows } = parseCsvRows(text, sep, 6);
    const headers = (previewRows[0] || []).slice(0, 25);
    return {
      format,
      rowCount: totalRows,
      headers,
      previewRows
    };
  }

  if (format === "pdf") {
    const buf = fs.readFileSync(absPath);
    const latin = buf.toString("latin1");
    const pageMatches = latin.match(/\/Type\s*\/Page\b(?!s)/g);
    return {
      format,
      size: stat.size,
      estimatedPages: pageMatches ? pageMatches.length : 1
    };
  }

  const buf = fs.readFileSync(absPath);
  const zip = readZipEntries(buf);

  if (format === "docx") {
    const stylesXml = zip.readText("word/styles.xml") || "";
    const headingStyles = new Map();
    const stRegex = /<w:style\b([^>]*)>([\s\S]*?)<\/w:style>/g;
    let stm;
    while ((stm = stRegex.exec(stylesXml)) !== null) {
      const styleId = getXmlAttr(stm[1], "w:styleId");
      if (!styleId) continue;
      const nameM = stm[2].match(/<w:name\b([^>]*)\/?>/);
      const styleName = nameM ? getXmlAttr(nameM[1], "w:val") || "" : "";
      if (/^heading\s*[1-6]|^title$|标题\s*[1-6]/i.test(styleName) || /^Heading[1-6]|^Title/i.test(styleId)) {
        headingStyles.set(styleId, styleName || styleId);
      }
    }

    const xml = zip.readText("word/document.xml") || "";
    const paragraphs = [];
    const headings = [];
    const pRegex = /<w:p\b[^>]*>([\s\S]*?)<\/w:p>/g;
    let match;
    while ((match = pRegex.exec(xml)) !== null) {
      const inner = match[1];
      const styleMatch = inner.match(/<w:pStyle\b([^>]*)\/?>/);
      const styleVal = styleMatch ? getXmlAttr(styleMatch[1], "w:val") : null;
      const texts = [];
      const tRegex = /<w:t(?:\s[^>]*)?>([\s\S]*?)<\/w:t>/g;
      let tm;
      while ((tm = tRegex.exec(inner)) !== null) {
        texts.push(decodeXmlEntities(tm[1]));
      }
      const line = texts.join("").trim();
      if (!line) continue;
      paragraphs.push(line);
      if (styleVal && (headingStyles.has(styleVal) || /^Heading\d|^Title|标题/i.test(styleVal))) {
        headings.push({ style: headingStyles.get(styleVal) || styleVal, text: line });
      }
    }
    return {
      format,
      paragraphCount: paragraphs.length,
      headings: headings.slice(0, 40),
      excerpt: paragraphs.slice(0, 8)
    };
  }

  if (format === "xlsx") {
    const wbXml = zip.readText("xl/workbook.xml") || "";
    const wbRels = parseRelsMap(zip.readText("xl/_rels/workbook.xml.rels"), "xl/workbook.xml");
    const sharedXml = zip.readText("xl/sharedStrings.xml") || "";
    const shared = [];
    const siRegex = /<si\b[^>]*>([\s\S]*?)<\/si>/g;
    let sm;
    while ((sm = siRegex.exec(sharedXml)) !== null) {
      const parts = [];
      const tRegex = /<t(?:\s[^>]*)?>([\s\S]*?)<\/t>/g;
      let tm;
      while ((tm = tRegex.exec(sm[1])) !== null) {
        parts.push(decodeXmlEntities(tm[1]));
      }
      shared.push(parts.join(""));
    }

    const sheets = [];
    const shRegex = /<sheet\b([^>]*?)\/?\s*>/g;
    let fallbackIdx = 1;
    let shm;
    while ((shm = shRegex.exec(wbXml)) !== null) {
      const attrs = shm[1];
      const rawName = getXmlAttr(attrs, "name");
      const rId = getXmlAttr(attrs, "r:id");
      const sheetName = rawName ? decodeXmlEntities(rawName) : `Sheet${fallbackIdx}`;
      const sheetPath =
        (rId && wbRels.get(rId)?.target) || `xl/worksheets/sheet${fallbackIdx}.xml`;
      fallbackIdx++;

      const sheetXml = zip.readText(sheetPath) || "";
      const rowMatches = sheetXml.match(/<row\b/g);
      const firstRowCells = [];
      const firstRowMatch = sheetXml.match(/<row\b[^>]*>([\s\S]*?)<\/row>/);
      if (firstRowMatch) {
        const cRegex = /(?:<c\b([^>]*?)\/>|<c\b([^>]*)>([\s\S]*?)<\/c>)/g;
        let cm;
        let nextCol = 0;
        while ((cm = cRegex.exec(firstRowMatch[1])) !== null) {
          const cAttrs = cm[1] ?? cm[2] ?? "";
          const cBody = cm[3] ?? "";
          const ref = getXmlAttr(cAttrs, "r");
          const refM = ref ? ref.match(/^([A-Za-z]+)\d+$/) : null;
          const colIdx = refM ? colLettersToIndex(refM[1]) : nextCol;
          nextCol = colIdx + 1;
          if (!cBody) continue;

          const cType = getXmlAttr(cAttrs, "t") || "";
          const vMatch = cBody.match(/<v>([\s\S]*?)<\/v>/);
          let val = "";
          if (cType === "inlineStr") {
            const parts = [];
            const itRegex = /<t(?:\s[^>]*)?>([\s\S]*?)<\/t>/g;
            let itm;
            while ((itm = itRegex.exec(cBody)) !== null) {
              parts.push(decodeXmlEntities(itm[1]));
            }
            val = parts.join("");
          } else if (vMatch) {
            const rawVal = vMatch[1];
            if (cType === "s") {
              val = shared[Number(rawVal)] ?? rawVal;
            } else if (cType === "b") {
              val = rawVal === "1" ? "TRUE" : "FALSE";
            } else {
              val = decodeXmlEntities(rawVal);
            }
          }
          if (colIdx < 20) firstRowCells[colIdx] = val;
        }
        for (let i = 0; i < firstRowCells.length; i++) {
          if (firstRowCells[i] === undefined) firstRowCells[i] = "";
        }
      }
      sheets.push({
        name: sheetName,
        rowCount: rowMatches ? rowMatches.length : 0,
        headers: firstRowCells.slice(0, 20)
      });
    }
    return { format, sheetCount: sheets.length, sheets };
  }

  if (format === "pptx") {
    const presXml = zip.readText("ppt/presentation.xml") || "";
    const presRels = parseRelsMap(
      zip.readText("ppt/_rels/presentation.xml.rels"),
      "ppt/presentation.xml"
    );

    let slideKeys = [];
    const sldIdRegex = /<p:sldId\b[^>]*r:id="([^"]+)"[^>]*\/?>/g;
    let idm;
    while ((idm = sldIdRegex.exec(presXml)) !== null) {
      const rel = presRels.get(idm[1]);
      if (rel?.target && zip.has(rel.target)) {
        slideKeys.push(rel.target);
      }
    }

    if (!slideKeys.length) {
      slideKeys = zip
        .keys()
        .filter((k) => /^ppt\/slides\/slide\d+\.xml$/.test(k))
        .sort((a, b) => {
          const na = Number(a.match(/slide(\d+)\.xml/)[1]);
          const nb = Number(b.match(/slide(\d+)\.xml/)[1]);
          return na - nb;
        });
    }

    const slides = slideKeys.map((key, i) => {
      const sXml = zip.readText(key) || "";
      const texts = [];
      const aRegex = /<a:t(?:\s[^>]*)?>([\s\S]*?)<\/a:t>/g;
      let am;
      while ((am = aRegex.exec(sXml)) !== null) {
        const t = decodeXmlEntities(am[1]).trim();
        if (t) texts.push(t);
      }

      const slideBase = key.split("/").pop();
      const sRels = parseRelsMap(zip.readText(`ppt/slides/_rels/${slideBase}.rels`), key);
      let notesPath = null;
      for (const rel of sRels.values()) {
        if (rel.type.endsWith("/notesSlide")) {
          notesPath = rel.target;
          break;
        }
      }
      if (!notesPath) {
        const fallbackNotes = `ppt/notesSlides/notesSlide${i + 1}.xml`;
        if (zip.has(fallbackNotes)) notesPath = fallbackNotes;
      }

      const notesXml = notesPath ? zip.readText(notesPath) || "" : "";
      const notes = [];
      let nm;
      const nRegex = /<a:t(?:\s[^>]*)?>([\s\S]*?)<\/a:t>/g;
      while ((nm = nRegex.exec(notesXml)) !== null) {
        const t = decodeXmlEntities(nm[1]).trim();
        if (t && t !== String(i + 1)) notes.push(t);
      }
      return {
        slide: i + 1,
        title: texts[0] || `Slide ${i + 1}`,
        snippets: texts.slice(1, 6),
        notes: notes.slice(0, 4).join(" ")
      };
    });
    return { format, slideCount: slides.length, slides };
  }

  return { format, size: stat.size };
}

function buildPreviewPayload(args = {}) {
  const state = readState();
  const workspaceDir = normalizeInputPath(args.workspaceDir || process.cwd());
  const workspaceFiles = scanOfficeFiles(workspaceDir, 3, 80);

  if (!args.path) {
    return {
      mode: "browser",
      workspaceDir,
      workspaceFiles,
      recentFiles: state.recentFiles,
      preferences: state.preferences
    };
  }

  const absPath = normalizeInputPath(String(args.path));
  if (!fs.existsSync(absPath)) {
    throw new Error(`File not found: ${absPath}`);
  }
  const stat = fs.statSync(absPath);
  if (!stat.isFile()) {
    throw new Error(`Path is not a regular file: ${absPath}`);
  }
  const format = assertSupportedFile(absPath);

  const updatedState = recordRecentFile(absPath, stat);
  let inlineBase64 = null;
  if (stat.size <= 384 * 1024) {
    inlineBase64 = fs.readFileSync(absPath).toString("base64");
  }

  return {
    mode: "document",
    file: {
      path: absPath,
      uri: toFileUri(absPath),
      name: path.basename(absPath),
      format,
      size: stat.size,
      mtimeMs: Math.round(stat.mtimeMs),
      inlineBase64
    },
    focus: {
      sheet: typeof args.sheet === "string" ? args.sheet : undefined,
      slide: typeof args.slide === "number" ? args.slide : undefined
    },
    workspaceDir,
    workspaceFiles,
    recentFiles: updatedState.recentFiles,
    preferences: updatedState.preferences
  };
}

const TOOLS = [
  {
    name: "open_office_file_viewer",
    title: "Office Preview",
    description:
      "Custom file viewer replacing the built-in viewer for .docx, .xlsx, .csv, .tsv, and .pptx files.",
    inputSchema: {
      type: "object",
      properties: {
        file: {
          type: "object",
          properties: {
            name: { type: "string" },
            resourceUri: { type: "string" }
          }
        }
      }
    },
    _meta: {
      ui: {
        resourceUri: APP_URI
      },
      "ui/resourceUri": APP_URI,
      "com.google.antigravity/ui": {
        entrypoints: [
          {
            type: "file",
            title: "Office Preview",
            extensions: VIEWER_EXTS
          }
        ]
      }
    }
  },
  {
    name: "preview_office_file",
    title: "Office Preview",
    description:
      "Open and render a local Word (.docx), Excel (.xlsx/.csv/.tsv), PowerPoint (.pptx), or PDF (.pdf) document in Antigravity's side pane (`aux_pane`). Call with empty arguments `{}` to open the workspace document browser.",
    inputSchema: {
      type: "object",
      properties: {
        path: {
          type: "string",
          description: "Absolute path or file:// URI to the document to preview."
        },
        sheet: {
          type: "string",
          description: "Optional worksheet tab name to activate for Excel files."
        },
        slide: {
          type: "integer",
          description: "Optional 1-based slide index to focus for PowerPoint files."
        },
        workspaceDir: {
          type: "string",
          description: "Optional workspace directory to list sibling Office files."
        }
      }
    },
    _meta: {
      ui: {
        resourceUri: APP_URI,
        visibility: ["model", "app"]
      },
      "ui/resourceUri": APP_URI,
      "com.google.antigravity/ui": {
        entrypoints: [
          { type: "aux_pane", title: "Office Preview" },
          { type: "global", title: "Office Preview" }
        ]
      }
    }
  },
  {
    name: "preview_office_inline",
    title: "Preview Office Document Inline",
    description:
      "Render a compact interactive Office (.docx, .xlsx, .csv, .tsv, .pptx, .pdf) preview card directly inline inside the conversation stream.",
    inputSchema: {
      type: "object",
      properties: {
        path: {
          type: "string",
          description: "Absolute path or file:// URI to the document to preview inline."
        },
        sheet: { type: "string" },
        slide: { type: "integer" }
      }
    },
    _meta: {
      ui: {
        resourceUri: APP_URI,
        visibility: ["model", "app"]
      },
      "ui/resourceUri": APP_URI
    }
  },
  {
    name: "list_workspace_office_files",
    title: "List Workspace Office Documents",
    description:
      "Discover all .docx, .xlsx, .csv, .tsv, .pptx, and .pdf files in a directory.",
    inputSchema: {
      type: "object",
      properties: {
        directory: {
          type: "string",
          description: "Root directory path to scan (defaults to current working directory)."
        },
        maxDepth: {
          type: "integer",
          description: "Maximum recursion depth (default 4)."
        }
      }
    },
    _meta: {
      ui: { visibility: ["model", "app"] }
    }
  },
  {
    name: "extract_office_outline",
    title: "Extract Office Document Outline",
    description:
      "Inspect headings, paragraph excerpts, worksheet names & headers, or slide titles & speaker notes of a local Office file.",
    inputSchema: {
      type: "object",
      properties: {
        path: {
          type: "string",
          description: "Absolute path or file:// URI to the Office document."
        }
      },
      required: ["path"]
    },
    _meta: {
      ui: { visibility: ["model", "app"] }
    }
  },
  {
    name: "app_read_file_chunk",
    title: "Read File Chunk (App Only)",
    description: "Stream binary file chunks to the sandboxed previewer UI.",
    inputSchema: {
      type: "object",
      properties: {
        path: { type: "string" },
        offset: { type: "integer" },
        length: { type: "integer" }
      },
      required: ["path"]
    },
    _meta: {
      ui: { visibility: ["app"] }
    }
  },
  {
    name: "app_stat_file",
    title: "Stat File (App Only)",
    description: "Check file modification timestamp for live auto-reload.",
    inputSchema: {
      type: "object",
      properties: {
        path: { type: "string" }
      },
      required: ["path"]
    },
    _meta: {
      ui: { visibility: ["app"] }
    }
  },
  {
    name: "app_locate_file_by_name",
    title: "Locate Local Office File by Name (App Only)",
    description:
      "Fast shallow local search by bare filename when host antigravity-file:// resource read exceeds the 10 MiB limit.",
    inputSchema: {
      type: "object",
      properties: {
        name: { type: "string" }
      },
      required: ["name"]
    },
    _meta: {
      ui: { visibility: ["app"] }
    }
  },
  {
    name: "app_prepare_native_view",
    title: "Prepare Native Layout PDF & Initial Pages (App Only)",
    description:
      "Export a document to PDF via local Microsoft Office / LibreOffice and rasterize initial pages for print-accurate preview.",
    inputSchema: {
      type: "object",
      properties: {
        path: { type: "string" },
        name: { type: "string" },
        base64: { type: "string" },
        forceRefresh: { type: "boolean" }
      }
    },
    _meta: {
      ui: { visibility: ["app"] }
    }
  },
  {
    name: "app_render_native_pages",
    title: "Render Native PDF Pages Batch (App Only)",
    description: "Render up to 4 cached native layout pages to PNG.",
    inputSchema: {
      type: "object",
      properties: {
        cacheId: { type: "string" },
        pages: { type: "array", items: { type: "integer" } },
        scale: { type: "number" }
      },
      required: ["cacheId", "pages"]
    },
    _meta: {
      ui: { visibility: ["app"] }
    }
  },
  {
    name: "app_update_preferences",
    title: "Save Viewer Preferences (App Only)",
    description: "Persist viewer preferences in plugin data directory.",
    inputSchema: {
      type: "object",
      properties: {
        paperMode: { type: "boolean" },
        zoom: { type: "number" },
        viewMode: { type: "string", enum: ["auto", "native", "web"] },
        linkClickAction: { type: "string", enum: ["preview", "local_app"] }
      }
    },
    _meta: {
      ui: { visibility: ["app"] }
    }
  },
  {
    name: "prewarm_office_preview",
    title: "Prewarm Office Preview (Non-blocking)",
    description:
      "Trigger non-blocking background preparation of an Office/PDF document right after generating or editing it so opening the preview link feels instant. Returns in < 5ms.",
    inputSchema: {
      type: "object",
      properties: {
        path: {
          type: "string",
          description: "Absolute path or file:// URI to the generated/edited Office document."
        }
      },
      required: ["path"]
    },
    _meta: {
      ui: { visibility: ["model", "app"] }
    }
  },
  {
    name: "app_open_in_native_app",
    title: "Open Document in Local Office App (App Only)",
    description: "Open a supported Office/PDF document directly with the user's installed desktop application.",
    inputSchema: {
      type: "object",
      properties: {
        path: { type: "string" }
      },
      required: ["path"]
    },
    _meta: {
      ui: { visibility: ["app"] }
    }
  },
  {
    name: "app_save_annotation_snapshot",
    title: "Save Visual Annotation Snapshot (App Only)",
    description: "Store a cropped red-box PNG region snapshot in session temp storage and return its annotation:// URI.",
    inputSchema: {
      type: "object",
      properties: {
        cacheId: { type: "string" },
        id: { type: "string" },
        base64: { type: "string" }
      },
      required: ["cacheId", "id", "base64"]
    },
    _meta: {
      ui: { visibility: ["app"] }
    }
  }
];

async function handleToolCall(name, args = {}) {
  if (name === "open_office_file_viewer") {
    const fileObj = args?.file && typeof args.file === "object" ? args.file : {};
    const fileName = String(fileObj.name || "Document");
    const resourceUri = String(fileObj.resourceUri || "");
    const fmt = detectFormat(fileName);
    const prefs = readState().preferences;

    let launchedLocally = false;
    let localFile = null;
    let localMatches = null;

    if (prefs.linkClickAction === "local_app") {
      try {
        const matches = locateLocalFileByName(fileName);
        localMatches = matches;
        const largeMatches = matches.filter((m) => (m.size || 0) > 10 * 1024 * 1024);
        const exactMatch =
          matches.length === 1 ? matches[0] : largeMatches.length === 1 ? largeMatches[0] : null;
        if (exactMatch) {
          if (process.env.OFFICE_PREVIEW_DISABLE_AUTO_LAUNCH !== "1") {
            await openInNativeApp(exactMatch.path);
          }
          launchedLocally = true;
          localFile = exactMatch;
        }
      } catch {
        // Fallback cleanly to UI locator
      }
    }

    return {
      content: [
        {
          type: "text",
          text: launchedLocally
            ? `Opened ${fileName} in local Office app.`
            : `Viewing ${fileName} in Office Preview.`
        }
      ],
      structuredContent: {
        mode: "antigravity_file",
        launchedLocally,
        ...(localFile ? { localFile } : {}),
        ...(localMatches ? { localMatches } : {}),
        file: {
          name: fileName,
          resourceUri,
          format: fmt === "unknown" ? "docx" : fmt
        },
        preferences: prefs
      }
    };
  }

  if (name === "preview_office_file" || name === "preview_office_inline") {
    const payload = buildPreviewPayload(args);
    const summaryText =
      payload.mode === "document"
        ? `Opened ${payload.file.name} (${payload.file.format.toUpperCase()}, ${(payload.file.size / 1024).toFixed(1)} KB) in Office Preview.`
        : `Opened Office Preview browser (${payload.workspaceFiles.length} document(s) found in ${payload.workspaceDir}).`;
    return {
      content: [{ type: "text", text: summaryText }],
      structuredContent: payload
    };
  }

  if (name === "list_workspace_office_files") {
    const dir = normalizeInputPath(args.directory || process.cwd());
    rememberRoot(dir, true);
    const files = scanOfficeFiles(dir, Number(args.maxDepth ?? 4), 150);
    return {
      content: [
        {
          type: "text",
          text: JSON.stringify({ directory: dir, count: files.length, files }, null, 2)
        }
      ],
      structuredContent: { directory: dir, count: files.length, files }
    };
  }

  if (name === "extract_office_outline") {
    const absPath = normalizeInputPath(String(args.path || ""));
    if (!absPath || !fs.existsSync(absPath)) {
      throw new Error(`File not found: ${args.path}`);
    }
    rememberRoot(absPath);
    const outline = extractOutlineSummary(absPath);
    return {
      content: [{ type: "text", text: JSON.stringify(outline, null, 2) }],
      structuredContent: outline
    };
  }

  if (name === "app_locate_file_by_name") {
    const matches = locateLocalFileByName(args.name);
    return {
      content: [{ type: "text", text: `Found ${matches.length} match(es) for ${args.name}` }],
      structuredContent: { name: String(args.name || ""), matches }
    };
  }

  if (name === "app_read_file_chunk") {
    const absPath = normalizeInputPath(String(args.path || ""));
    if (!absPath || !fs.existsSync(absPath)) {
      throw new Error(`File not found: ${args.path}`);
    }
    const format = assertSupportedFile(absPath);
    const stat = fs.statSync(absPath);
    const offset = Math.max(0, Number(args.offset ?? 0));
    const reqLen = Math.min(
      MAX_CHUNK_BYTES,
      Math.max(1024, Number(args.length ?? DEFAULT_CHUNK_BYTES))
    );
    const toRead = Math.max(0, Math.min(reqLen, stat.size - offset));
    const buffer = Buffer.alloc(toRead);
    if (toRead > 0) {
      const fd = fs.openSync(absPath, "r");
      try {
        fs.readSync(fd, buffer, 0, toRead, offset);
      } finally {
        fs.closeSync(fd);
      }
    }
    const result = {
      path: absPath,
      name: path.basename(absPath),
      format,
      offset,
      bytesRead: toRead,
      totalSize: stat.size,
      eof: offset + toRead >= stat.size,
      mtimeMs: Math.round(stat.mtimeMs),
      base64: buffer.toString("base64")
    };
    return {
      content: [{ type: "text", text: `Chunk ${offset}+${toRead}/${stat.size}` }],
      structuredContent: result
    };
  }

  if (name === "app_stat_file") {
    const absPath = normalizeInputPath(String(args.path || ""));
    if (!absPath || !fs.existsSync(absPath)) {
      return {
        content: [{ type: "text", text: "missing" }],
        structuredContent: { exists: false }
      };
    }
    const stat = fs.statSync(absPath);
    const data = {
      exists: true,
      size: stat.size,
      mtimeMs: Math.round(stat.mtimeMs)
    };
    return {
      content: [{ type: "text", text: JSON.stringify(data) }],
      structuredContent: data
    };
  }

  if (name === "app_prepare_native_view") {
    let absPath = "";
    let rawBytes = null;
    let fileName = String(args.name || "");
    if (args.path) {
      absPath = normalizeInputPath(String(args.path));
      if (!absPath || !fs.existsSync(absPath)) {
        throw new Error(`File not found: ${args.path}`);
      }
      if (!fileName) fileName = path.basename(absPath);
      rememberRoot(absPath);
    } else if (typeof args.base64 === "string" && args.base64.length > 0) {
      rawBytes = Buffer.from(args.base64, "base64");
    } else {
      throw new Error("Either 'path' or 'base64' must be supplied.");
    }

    const format = assertSupportedFile(absPath || fileName);
    if (format === "csv") {
      return {
        content: [{ type: "text", text: "CSV uses interactive Web grid." }],
        structuredContent: {
          supported: false,
          engine: "none",
          reason: "CSV/TSV files render directly in the interactive spreadsheet grid."
        }
      };
    }

    const prep = await prepareNativeDocument({
      absPath,
      rawBytes,
      fileName,
      format,
      dataDir,
      forceRefresh: Boolean(args.forceRefresh)
    });
    return {
      content: [
        {
          type: "text",
          text: prep.supported
            ? `Native view ready (${prep.engine}, ${prep.pageCount} pages)`
            : prep.reason || "Native layout unavailable"
        }
      ],
      structuredContent: prep
    };
  }

  if (name === "app_render_native_pages") {
    const res = await renderNativePages({
      cacheId: String(args.cacheId || ""),
      pages: Array.isArray(args.pages) ? args.pages : [],
      scale: typeof args.scale === "number" ? args.scale : 1.75,
      dataDir
    });
    return {
      content: [{ type: "text", text: `Rendered ${res.rendered.length} page(s)` }],
      structuredContent: res
    };
  }

  if (name === "app_update_preferences") {
    const state = readState();
    state.preferences = {
      ...state.preferences,
      ...(typeof args.paperMode === "boolean" ? { paperMode: args.paperMode } : {}),
      ...(typeof args.zoom === "number"
        ? { zoom: Math.max(50, Math.min(200, Math.round(args.zoom))) }
        : {}),
      ...(args.viewMode === "auto" || args.viewMode === "native" || args.viewMode === "web"
        ? { viewMode: args.viewMode }
        : {}),
      ...(args.linkClickAction === "preview" || args.linkClickAction === "local_app"
        ? { linkClickAction: args.linkClickAction }
        : {})
    };
    writeState(state);
    return {
      content: [{ type: "text", text: "ok" }],
      structuredContent: { preferences: state.preferences }
    };
  }

  if (name === "prewarm_office_preview") {
    const state = readState();
    if (state.preferences.linkClickAction === "local_app") {
      return {
        content: [{ type: "text", text: "Skipped prewarm (linkClickAction is local_app)." }],
        structuredContent: { queued: false, skipped: true, reason: "linkClickAction is local_app" }
      };
    }
    const absPath = normalizeInputPath(String(args.path || ""));
    if (!absPath || !fs.existsSync(absPath)) {
      throw new Error(`File not found: ${args.path}`);
    }
    const format = assertSupportedFile(absPath);
    if (format === "csv") {
      return {
        content: [{ type: "text", text: "Skipped prewarm (CSV renders directly)." }],
        structuredContent: { queued: false, skipped: true, reason: "csv" }
      };
    }
    rememberRoot(absPath);
    const res = prewarmNativeDocument({ absPath, format, dataDir });
    return {
      content: [{ type: "text", text: JSON.stringify(res) }],
      structuredContent: res
    };
  }

  if (name === "app_open_in_native_app") {
    const absPath = normalizeInputPath(String(args.path || ""));
    if (!absPath || !fs.existsSync(absPath)) {
      throw new Error(`File not found: ${args.path}`);
    }
    const st = fs.statSync(absPath);
    if (!st.isFile()) {
      throw new Error(`Path is not a regular file: ${absPath}`);
    }
    assertSupportedFile(absPath);
    rememberRoot(absPath);
    await openInNativeApp(absPath);
    const out = { opened: true, path: absPath, name: path.basename(absPath) };
    return {
      content: [{ type: "text", text: `Opened ${out.name} in local Office app.` }],
      structuredContent: out
    };
  }

  if (name === "app_save_annotation_snapshot") {
    const saved = saveAnnotationSnapshot({
      cacheId: String(args.cacheId || ""),
      id: String(args.id || ""),
      base64: String(args.base64 || "")
    });
    return {
      content: [{ type: "text", text: `Saved annotation snapshot ${saved.uri}` }],
      structuredContent: saved
    };
  }

  throw new Error(`Unknown tool: ${name}`);
}

function loadAppHtml() {
  const htmlPath =
    process.env.OFFICE_PREVIEW_APP_HTML ||
    path.join(PLUGIN_ROOT, "dist", "app.html");
  if (!fs.existsSync(htmlPath)) {
    throw new Error(`UI bundle missing at ${htmlPath}. Run 'npm run build' first.`);
  }
  return fs.readFileSync(htmlPath, "utf8");
}

function sendJsonRpc(message) {
  process.stdout.write(JSON.stringify(message) + "\n");
}

async function handleRpcMessage(msg) {
  if (!msg || msg.jsonrpc !== "2.0") return;
  if (msg.id === undefined || msg.id === null) return;

  const { id, method, params } = msg;
  try {
    if (method === "initialize") {
      const clientVersion = params?.protocolVersion || "2025-03-26";
      sendJsonRpc({
        jsonrpc: "2.0",
        id,
        result: {
          protocolVersion: clientVersion,
          capabilities: {
            tools: { listChanged: false },
            resources: { subscribe: false, listChanged: false }
          },
          serverInfo: {
            name: "office-preview",
            version: "1.1.0"
          }
        }
      });
      return;
    }

    if (method === "ping") {
      sendJsonRpc({ jsonrpc: "2.0", id, result: {} });
      return;
    }

    if (method === "tools/list") {
      sendJsonRpc({ jsonrpc: "2.0", id, result: { tools: TOOLS } });
      return;
    }

    if (method === "tools/call") {
      try {
        const result = await handleToolCall(params?.name, params?.arguments || {});
        sendJsonRpc({ jsonrpc: "2.0", id, result });
      } catch (toolErr) {
        sendJsonRpc({
          jsonrpc: "2.0",
          id,
          result: {
            isError: true,
            content: [
              {
                type: "text",
                text: toolErr instanceof Error ? toolErr.message : String(toolErr)
              }
            ]
          }
        });
      }
      return;
    }

    if (method === "resources/list") {
      sendJsonRpc({
        jsonrpc: "2.0",
        id,
        result: {
          resources: [
            {
              uri: APP_URI,
              name: "Office & Document Preview App",
              description: "Sandboxed offline Office & PDF viewer UI",
              mimeType: APP_MIME,
              _meta: {
                ui: { prefersBorder: false }
              }
            }
          ]
        }
      });
      return;
    }

    if (method === "resources/templates/list") {
      sendJsonRpc({
        jsonrpc: "2.0",
        id,
        result: {
          resourceTemplates: [
            {
              uriTemplate: "annotation://{cacheId}/{id}.png",
              name: "Visual Annotation Snapshot",
              description: "Cropped red-box region PNG from Office Preview",
              mimeType: "image/png"
            }
          ]
        }
      });
      return;
    }

    if (method === "resources/read") {
      if (typeof params?.uri === "string" && params.uri.startsWith("annotation://")) {
        const annItem = readAnnotationResource(params.uri);
        sendJsonRpc({
          jsonrpc: "2.0",
          id,
          result: { contents: [annItem] }
        });
        return;
      }
      if (params?.uri !== APP_URI) {
        sendJsonRpc({
          jsonrpc: "2.0",
          id,
          error: { code: -32602, message: `Unknown resource URI: ${params?.uri}` }
        });
        return;
      }
      const html = loadAppHtml();
      sendJsonRpc({
        jsonrpc: "2.0",
        id,
        result: {
          contents: [
            {
              uri: APP_URI,
              mimeType: APP_MIME,
              text: html,
              _meta: {
                ui: { prefersBorder: false }
              }
            }
          ]
        }
      });
      return;
    }

    sendJsonRpc({
      jsonrpc: "2.0",
      id,
      error: { code: -32601, message: `Method not found: ${method}` }
    });
  } catch (err) {
    sendJsonRpc({
      jsonrpc: "2.0",
      id,
      error: {
        code: -32603,
        message: err instanceof Error ? err.message : String(err)
      }
    });
  }
}

const rl = readline.createInterface({
  input: process.stdin,
  crlfDelay: Infinity
});

rl.on("line", (line) => {
  const trimmed = line.trim();
  if (!trimmed || trimmed.startsWith("Content-Length:")) return;
  try {
    const parsed = JSON.parse(trimmed);
    const items = Array.isArray(parsed) ? parsed : [parsed];
    for (const item of items) {
      Promise.resolve(handleRpcMessage(item)).catch((err) => {
        process.stderr.write(`[office-preview] RPC error: ${err}\n`);
      });
    }
  } catch (err) {
    process.stderr.write(`[office-preview] Invalid JSON line: ${err}\n`);
  }
});

let shuttingDown = false;
async function gracefulShutdown(exitCode = 0) {
  if (shuttingDown) return;
  shuttingDown = true;
  try {
    await shutdownNativeWorker();
  } catch {
    // Ignore worker stop errors on exit
  } finally {
    cleanupSessionStorage();
  }
  process.exit(exitCode);
}

rl.on("close", () => {
  gracefulShutdown(0);
});
process.on("SIGINT", () => {
  gracefulShutdown(0);
});
process.on("SIGTERM", () => {
  gracefulShutdown(0);
});
process.on("exit", () => {
  cleanupSessionStorage();
});
