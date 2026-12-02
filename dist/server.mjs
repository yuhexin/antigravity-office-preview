#!/usr/bin/env node
/**
 * Antigravity Office & Document Preview — Zero-Dependency Node.js MCP Server
 *
 * Implements Model Context Protocol (stdio JSON-RPC 2.0) + MCP Apps (SEP-1865)
 * plus Google Antigravity `aux_pane` and `global` UI entrypoints.
 *
 * Designed to run out-of-the-box on Node.js >= 18 using only built-in `node:*`
 * modules (zero runtime npm install required when cloning the repository).
 */

import fs from "node:fs";
import path from "node:path";
import os from "node:os";
import zlib from "node:zlib";
import readline from "node:readline";
import { fileURLToPath, pathToFileURL } from "node:url";

const __filename = fileURLToPath(import.meta.url);
const __dirname = path.dirname(__filename);
const PLUGIN_ROOT = path.resolve(__dirname, "..");

const APP_URI = "ui://office-preview/app.html";
const APP_MIME = "text/html;profile=mcp-app";
const SUPPORTED_EXTS = new Set([
  ".docx",
  ".xlsx",
  ".xls",
  ".csv",
  ".tsv",
  ".pptx",
  ".pdf"
]);
const DEFAULT_CHUNK_BYTES = 512 * 1024; // 512 KiB (< 1 MiB trajectory step limit)
const MAX_CHUNK_BYTES = 700 * 1024;

// Parse CLI flags (--data-dir=...)
let dataDir =
  process.env.OFFICE_PREVIEW_DATA_DIR ||
  path.join(os.homedir(), ".gemini", "config", "plugin-data", "office-preview");
for (const arg of process.argv.slice(2)) {
  if (arg.startsWith("--data-dir=")) {
    dataDir = arg.slice("--data-dir=".length).trim() || dataDir;
  }
}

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
    case ".xls":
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
        preferences:
          parsed.preferences && typeof parsed.preferences === "object"
            ? parsed.preferences
            : { paperMode: true, zoom: 100 }
      };
    }
  } catch {
    // Return defaults on parse failure
  }
  return {
    recentFiles: [],
    preferences: { paperMode: true, zoom: 100 }
  };
}

function writeState(nextState) {
  const stateFile = ensureStateFile();
  try {
    fs.writeFileSync(stateFile, JSON.stringify(nextState, null, 2), "utf8");
  } catch {
    // Best-effort persistence
  }
}

function recordRecentFile(absPath, stat) {
  const state = readState();
  const entry = {
    path: absPath,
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
  writeState(state);
  return state;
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

/**
 * Minimal pure-Node ZIP Central Directory reader using `node:zlib.inflateRawSync`
 * for server-side `extract_office_outline` inspection without external dependencies.
 */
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
      .toString("utf8");
    ptr += 46 + nameLen + extraLen + commentLen;

    if (localHeaderOffset + 30 > buffer.length) continue;
    const lfNameLen = buffer.readUInt16LE(localHeaderOffset + 26);
    const lfExtraLen = buffer.readUInt16LE(localHeaderOffset + 28);
    const dataStart = localHeaderOffset + 30 + lfNameLen + lfExtraLen;
    const rawSlice = buffer.subarray(dataStart, dataStart + compSize);
    entries.set(entryName, { method, rawSlice });
  }
  return {
    has: (name) => entries.has(name),
    keys: () => Array.from(entries.keys()),
    readText: (name) => {
      const item = entries.get(name);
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
    .replace(/&lt;/g, "<")
    .replace(/&gt;/g, ">")
    .replace(/&quot;/g, '"')
    .replace(/&apos;/g, "'")
    .replace(/&amp;/g, "&");
}

function extractOutlineSummary(absPath) {
  const format = detectFormat(absPath);
  const stat = fs.statSync(absPath);

  if (format === "csv") {
    const text = fs.readFileSync(absPath, "utf8");
    const lines = text.split(/\r?\n/).filter((l) => l.length > 0);
    const sep = absPath.toLowerCase().endsWith(".tsv") ? "\t" : ",";
    const headers = (lines[0] || "").split(sep).map((s) => s.trim());
    return {
      format,
      rowCount: lines.length,
      headers: headers.slice(0, 25),
      previewRows: lines.slice(0, 6)
    };
  }

  if (format === "pdf") {
    const buf = fs.readFileSync(absPath);
    const latin = buf.toString("latin1");
    const pageMatches = latin.match(/\/Type\s*\/Page\b/g);
    return {
      format,
      size: stat.size,
      estimatedPages: pageMatches ? pageMatches.length : undefined
    };
  }

  const buf = fs.readFileSync(absPath);
  const zip = readZipEntries(buf);

  if (format === "docx") {
    const xml = zip.readText("word/document.xml") || "";
    const paragraphs = [];
    const headings = [];
    const pRegex = /<w:p\b[^>]*>([\s\S]*?)<\/w:p>/g;
    let match;
    while ((match = pRegex.exec(xml)) !== null) {
      const inner = match[1];
      const styleMatch = inner.match(/<w:pStyle\s+w:val="([^"]+)"/);
      const texts = [];
      const tRegex = /<w:t(?:\s[^>]*)?>([\s\S]*?)<\/w:t>/g;
      let tm;
      while ((tm = tRegex.exec(inner)) !== null) {
        texts.push(decodeXmlEntities(tm[1]));
      }
      const line = texts.join("").trim();
      if (!line) continue;
      paragraphs.push(line);
      if (styleMatch && /^Heading\d|^Title|标题/i.test(styleMatch[1])) {
        headings.push({ style: styleMatch[1], text: line });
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
    const shRegex = /<sheet\b[^>]*name="([^"]+)"[^>]*>/g;
    let idx = 1;
    let shm;
    while ((shm = shRegex.exec(wbXml)) !== null) {
      const sheetXml = zip.readText(`xl/worksheets/sheet${idx}.xml`) || "";
      const rowMatches = sheetXml.match(/<row\b/g);
      const firstRowCells = [];
      const firstRowMatch = sheetXml.match(/<row\b[^>]*>([\s\S]*?)<\/row>/);
      if (firstRowMatch) {
        const cRegex = /<c\b([^>]*)>([\s\S]*?)<\/c>/g;
        let cm;
        while ((cm = cRegex.exec(firstRowMatch[1])) !== null) {
          const attrs = cm[1];
          const vMatch = cm[2].match(/<v>([\s\S]*?)<\/v>/);
          if (vMatch) {
            const rawVal = vMatch[1];
            if (/t="s"/.test(attrs)) {
              firstRowCells.push(shared[Number(rawVal)] ?? rawVal);
            } else {
              firstRowCells.push(decodeXmlEntities(rawVal));
            }
          }
        }
      }
      sheets.push({
        name: decodeXmlEntities(shm[1]),
        rowCount: rowMatches ? rowMatches.length : 0,
        headers: firstRowCells.slice(0, 20)
      });
      idx++;
    }
    return { format, sheetCount: sheets.length, sheets };
  }

  if (format === "pptx") {
    const slideKeys = zip
      .keys()
      .filter((k) => /^ppt\/slides\/slide\d+\.xml$/.test(k))
      .sort((a, b) => {
        const na = Number(a.match(/slide(\d+)\.xml/)[1]);
        const nb = Number(b.match(/slide(\d+)\.xml/)[1]);
        return na - nb;
      });
    const slides = slideKeys.map((key, i) => {
      const sXml = zip.readText(key) || "";
      const texts = [];
      const aRegex = /<a:t>([\s\S]*?)<\/a:t>/g;
      let am;
      while ((am = aRegex.exec(sXml)) !== null) {
        const t = decodeXmlEntities(am[1]).trim();
        if (t) texts.push(t);
      }
      const notesXml =
        zip.readText(`ppt/notesSlides/notesSlide${i + 1}.xml`) || "";
      const notes = [];
      let nm;
      while ((nm = aRegex.exec(notesXml)) !== null) {
        const t = decodeXmlEntities(nm[1]).trim();
        if (t) notes.push(t);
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
  const format = detectFormat(absPath);
  if (format === "unknown") {
    throw new Error(
      `Unsupported file extension "${path.extname(absPath)}". Supported: .docx, .xlsx, .xls, .csv, .tsv, .pptx, .pdf`
    );
  }

  const updatedState = recordRecentFile(absPath, stat);
  // If file <= 384 KiB, include initial base64 inline for instant zero-RTT render;
  // larger files automatically stream via `app_read_file_chunk` to stay well under 1 MiB!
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
      "Custom file viewer replacing the built-in viewer for .docx, .xlsx, .xls, .csv, .tsv, and .pptx files.",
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
            extensions: [".docx", ".xlsx", ".xls", ".csv", ".tsv", ".pptx"]
          }
        ]
      }
    }
  },
  {
    name: "preview_office_file",
    title: "Office Preview",
    description:
      "Open and render a local Word (.docx), Excel (.xlsx/.xls/.csv/.tsv), PowerPoint (.pptx), or PDF (.pdf) document in Antigravity's side pane (`aux_pane`). Call with empty arguments `{}` to open the workspace document browser.",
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
      "Render a compact interactive Office (.docx, .xlsx, .csv, .pptx, .pdf) preview card directly inline inside the conversation stream.",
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
      "Discover all .docx, .xlsx, .xls, .csv, .tsv, .pptx, and .pdf files in a directory.",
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
      "Inspect headings, paragraph excerpts, worksheet names & headers, or slide titles & speaker notes of a local Office file without external Python dependencies.",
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
    name: "app_update_preferences",
    title: "Save Viewer Preferences (App Only)",
    description: "Persist viewer preferences in plugin data directory.",
    inputSchema: {
      type: "object",
      properties: {
        paperMode: { type: "boolean" },
        zoom: { type: "number" }
      }
    },
    _meta: {
      ui: { visibility: ["app"] }
    }
  }
];

function handleToolCall(name, args = {}) {
  if (name === "open_office_file_viewer") {
    const fileObj = args?.file && typeof args.file === "object" ? args.file : {};
    const fileName = String(fileObj.name || "Document");
    const resourceUri = String(fileObj.resourceUri || "");
    const fmt = detectFormat(fileName);
    return {
      content: [{ type: "text", text: `Viewing ${fileName} in Office Preview.` }],
      structuredContent: {
        mode: "antigravity_file",
        file: {
          name: fileName,
          resourceUri,
          format: fmt === "unknown" ? "docx" : fmt
        },
        preferences: readState().preferences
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
    const outline = extractOutlineSummary(absPath);
    return {
      content: [{ type: "text", text: JSON.stringify(outline, null, 2) }],
      structuredContent: outline
    };
  }

  if (name === "app_read_file_chunk") {
    const absPath = normalizeInputPath(String(args.path || ""));
    if (!absPath || !fs.existsSync(absPath)) {
      throw new Error(`File not found: ${args.path}`);
    }
    const format = detectFormat(absPath);
    if (format === "unknown") {
      throw new Error(`Access denied for unsupported file type: ${absPath}`);
    }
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

  if (name === "app_update_preferences") {
    const state = readState();
    state.preferences = {
      ...state.preferences,
      ...(typeof args.paperMode === "boolean" ? { paperMode: args.paperMode } : {}),
      ...(typeof args.zoom === "number" ? { zoom: args.zoom } : {})
    };
    writeState(state);
    return {
      content: [{ type: "text", text: "ok" }],
      structuredContent: { preferences: state.preferences }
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

function handleRpcMessage(msg) {
  if (!msg || msg.jsonrpc !== "2.0") return;

  // Notifications have no `id`
  if (msg.id === undefined || msg.id === null) {
    return;
  }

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
            version: "1.0.0"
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
        const result = handleToolCall(params?.name, params?.arguments || {});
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
      sendJsonRpc({ jsonrpc: "2.0", id, result: { resourceTemplates: [] } });
      return;
    }

    if (method === "resources/read") {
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
    if (Array.isArray(parsed)) {
      for (const item of parsed) handleRpcMessage(item);
    } else {
      handleRpcMessage(parsed);
    }
  } catch (err) {
    process.stderr.write(`[office-preview] Invalid JSON line: ${err}\n`);
  }
});
