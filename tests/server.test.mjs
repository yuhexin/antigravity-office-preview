/**
 * End-to-end automated test suite for `scripts/mcp-server.mjs`, `plugin.json`,
 * and `dist/app.html` over MCP JSON-RPC stdio.
 * Generates temporary OOXML/PDF/CSV fixtures in `os.tmpdir()` and cleans up.
 */

import assert from "node:assert/strict";
import fs from "node:fs";
import os from "node:os";
import path from "node:path";
import zlib from "node:zlib";
import { spawn } from "node:child_process";
import { fileURLToPath, pathToFileURL } from "node:url";
import { pruneNativeCache } from "../scripts/native-renderer.mjs";

const __dirname = path.dirname(fileURLToPath(import.meta.url));
const rootDir = path.resolve(__dirname, "..");
const serverPath = path.join(rootDir, "scripts", "mcp-server.mjs");

function crc32(buf) {
  let c = 0xffffffff;
  for (let i = 0; i < buf.length; i++) {
    c ^= buf[i];
    for (let k = 0; k < 8; k++) {
      c = c & 1 ? 0xedb88320 ^ (c >>> 1) : c >>> 1;
    }
  }
  return (c ^ 0xffffffff) >>> 0;
}

function makeZip(entriesObj) {
  const localParts = [];
  const centralParts = [];
  let offset = 0;
  const entries = Object.entries(entriesObj);

  for (const [name, content] of entries) {
    const nameBuf = Buffer.from(name, "utf8");
    const rawBuf = Buffer.isBuffer(content) ? content : Buffer.from(content, "utf8");
    const compBuf = zlib.deflateRawSync(rawBuf);
    const crc = crc32(rawBuf);

    const lfh = Buffer.alloc(30);
    lfh.writeUInt32LE(0x04034b50, 0);
    lfh.writeUInt16LE(20, 4);
    lfh.writeUInt16LE(0x0800, 6);
    lfh.writeUInt16LE(8, 8);
    lfh.writeUInt32LE(crc, 14);
    lfh.writeUInt32LE(compBuf.length, 18);
    lfh.writeUInt32LE(rawBuf.length, 22);
    lfh.writeUInt16LE(nameBuf.length, 26);
    localParts.push(lfh, nameBuf, compBuf);

    const cdh = Buffer.alloc(46);
    cdh.writeUInt32LE(0x02014b50, 0);
    cdh.writeUInt16LE(20, 4);
    cdh.writeUInt16LE(20, 6);
    cdh.writeUInt16LE(0x0800, 8);
    cdh.writeUInt16LE(8, 10);
    cdh.writeUInt32LE(crc, 16);
    cdh.writeUInt32LE(compBuf.length, 20);
    cdh.writeUInt32LE(rawBuf.length, 24);
    cdh.writeUInt16LE(nameBuf.length, 28);
    cdh.writeUInt32LE(offset, 42);
    centralParts.push(cdh, nameBuf);

    offset += lfh.length + nameBuf.length + compBuf.length;
  }

  const centralBuf = Buffer.concat(centralParts);
  const eocd = Buffer.alloc(22);
  eocd.writeUInt32LE(0x06054b50, 0);
  eocd.writeUInt16LE(entries.length, 8);
  eocd.writeUInt16LE(entries.length, 10);
  eocd.writeUInt32LE(centralBuf.length, 12);
  eocd.writeUInt32LE(offset, 16);
  return Buffer.concat([...localParts, centralBuf, eocd]);
}

function createTempFixtures() {
  const tmpDir = fs.mkdtempSync(path.join(os.tmpdir(), "office-preview-test-"));
  const zhDir = path.join(tmpDir, "测试目录");
  fs.mkdirSync(zhDir, { recursive: true });

  const docxPath = path.join(zhDir, "报告.docx");
  fs.writeFileSync(
    docxPath,
    makeZip({
      "[Content_Types].xml": `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/><Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/></Types>`,
      "_rels/.rels": `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>`,
      "word/styles.xml": `<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:style w:type="paragraph" w:styleId="1"><w:name w:val="heading 1"/></w:style></w:styles>`,
      "word/document.xml": `<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body><w:p><w:pPr><w:pStyle w:val="1"/></w:pPr><w:r><w:t>Architecture &amp;lt;Spec&amp;gt;</w:t></w:r></w:p><w:p><w:r><w:t>Body text</w:t></w:r></w:p></w:body></w:document>`
    })
  );

  // Sheet mapped via workbook.xml.rels to custom path + self-closing B1 + sparse header C1
  const xlsxPath = path.join(tmpDir, "metrics.xlsx");
  fs.writeFileSync(
    xlsxPath,
    makeZip({
      "xl/workbook.xml": `<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets><sheet name="Q4 &amp; Summary" sheetId="1" r:id="rIdCustom"/></sheets></workbook>`,
      "xl/_rels/workbook.xml.rels": `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rIdCustom" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="/xl/worksheets/custom_sheet.xml"/></Relationships>`,
      "xl/sharedStrings.xml": `<sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><si><t>Module</t></si><si><t>Score</t></si></sst>`,
      "xl/worksheets/custom_sheet.xml": `<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData><row r="1"><c r="A1" t="s"><v>0</v></c><c r="B1"/><c r="C1" t="s"><v>1</v></c></row><row r="2"><c r="A2" t="inlineStr"><is><t>Parser</t></is></c><c r="C2"><v>99</v></c></row></sheetData></worksheet>`
    })
  );

  // PPTX with slide order reversed in presentation.xml + rels-mapped notesSlide2
  const pptxPath = path.join(tmpDir, "deck.pptx");
  fs.writeFileSync(
    pptxPath,
    makeZip({
      "ppt/presentation.xml": `<p:presentation xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><p:sldSz cx="12192000" cy="6858000"/><p:sldIdLst><p:sldId id="256" r:id="rId2"/><p:sldId id="257" r:id="rId1"/></p:sldIdLst></p:presentation>`,
      "ppt/_rels/presentation.xml.rels": `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Target="slides/slide1.xml"/><Relationship Id="rId2" Target="slides/slide2.xml"/></Relationships>`,
      "ppt/slides/slide1.xml": `<p:sld xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"><p:cSld><p:spTree><p:sp><p:txBody><a:p><a:r><a:t>Second Visual Slide</a:t></a:r></p:txBody></p:sp></p:spTree></p:cSld></p:sld>`,
      "ppt/slides/slide2.xml": `<p:sld xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"><p:cSld><p:spTree><p:sp><p:txBody><a:p><a:r><a:t>First Visual Slide</a:t></a:r></p:txBody></p:sp></p:spTree></p:cSld></p:sld>`,
      "ppt/slides/_rels/slide2.xml.rels": `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rIdN" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/notesSlide" Target="../notesSlides/notesSlide9.xml"/></Relationships>`,
      "ppt/notesSlides/notesSlide9.xml": `<p:notes xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"><p:cSld><p:spTree><p:sp><p:txBody><a:p><a:r><a:t>Mapped Speaker Note</a:t></a:r></p:txBody></p:sp></p:spTree></p:cSld></p:notes>`
    })
  );

  const csvPath = path.join(tmpDir, "data.csv");
  fs.writeFileSync(csvPath, '\uFEFF"Col, A",Col B\n"val, 1",42\n"val, 2",58\n', "utf8");

  const xlsPath = path.join(tmpDir, "legacy.xls");
  fs.writeFileSync(xlsPath, Buffer.from("not-a-zip"));

  const bigDocxPath = path.join(tmpDir, "large-chunk-test.docx");
  const bigBuf = Buffer.alloc(1250000, 0x41);
  bigBuf.write("PK\x03\x04", 0, "latin1");
  fs.writeFileSync(bigDocxPath, bigBuf);

  const dataDir = path.join(tmpDir, "plugin-data");
  return { tmpDir, docxPath, xlsxPath, pptxPath, csvPath, xlsPath, bigDocxPath, bigBuf, dataDir };
}

function startMcpClient(dataDir) {
  const proc = spawn(process.execPath, [serverPath, `--data-dir=${dataDir}`], {
    cwd: rootDir,
    stdio: ["pipe", "pipe", "pipe"],
    env: {
      ...process.env,
      OFFICE_PREVIEW_DISABLE_AUTO_LAUNCH: "1"
    }
  });

  let buffer = "";
  const waiters = new Map();

  proc.stdout.setEncoding("utf8");
  proc.stdout.on("data", (chunk) => {
    buffer += chunk;
    let nl;
    while ((nl = buffer.indexOf("\n")) >= 0) {
      const line = buffer.slice(0, nl).trim();
      buffer = buffer.slice(nl + 1);
      if (!line) continue;
      const msg = JSON.parse(line);
      if (msg.id !== undefined && waiters.has(msg.id)) {
        const resolve = waiters.get(msg.id);
        waiters.delete(msg.id);
        resolve(msg);
      }
    }
  });

  let nextId = 1;
  return {
    pid: proc.pid,
    request(method, params = {}) {
      const id = nextId++;
      return new Promise((resolve) => {
        waiters.set(id, resolve);
        proc.stdin.write(JSON.stringify({ jsonrpc: "2.0", id, method, params }) + "\n");
      });
    },
    closeGracefully() {
      return new Promise((resolve) => {
        const timer = setTimeout(() => {
          proc.kill();
          resolve();
        }, 4000);
        proc.once("exit", () => {
          clearTimeout(timer);
          resolve();
        });
        proc.stdin.end();
      });
    },
    close() {
      proc.stdin.end();
      proc.kill();
    }
  };
}

const fixtures = createTempFixtures();
const client = startMcpClient(fixtures.dataDir);

try {
  // 1. Validate plugin.json schema compliance
  const manifest = JSON.parse(fs.readFileSync(path.join(rootDir, "plugin.json"), "utf8"));
  assert.equal(manifest.name, "office-preview");
  assert.equal(typeof manifest.repository, "string", "plugin.json repository must be a string");
  assert.ok(manifest.$schema?.includes("antigravity.google/schemas/v1/plugin.json"));

  // 2. Initialize handshake
  const initRes = await client.request("initialize", {
    protocolVersion: "2025-03-26",
    capabilities: {},
    clientInfo: { name: "test-suite", version: "1.0.0" }
  });
  assert.equal(initRes.result.serverInfo.name, "office-preview");
  assert.ok(initRes.result.capabilities.resources);

  // 3. Tools list & file entrypoint extensions (must NOT claim .xls)
  const toolsRes = await client.request("tools/list");
  assert.equal(toolsRes.result.tools.length, 14);
  const viewerTool = toolsRes.result.tools.find((t) => t.name === "open_office_file_viewer");
  const exts = viewerTool._meta["com.google.antigravity/ui"].entrypoints[0].extensions;
  assert.deepEqual(exts, [".docx", ".xlsx", ".csv", ".tsv", ".pptx"]);
  for (const appTool of [
    "app_locate_file_by_name",
    "app_prepare_native_view",
    "app_render_native_pages",
    "app_open_in_native_app",
    "app_save_annotation_snapshot"
  ]) {
    const found = toolsRes.result.tools.find((t) => t.name === appTool);
    assert.ok(found, `${appTool} must be registered`);
    assert.deepEqual(found._meta.ui.visibility, ["app"]);
  }
  const prewarmTool = toolsRes.result.tools.find((t) => t.name === "prewarm_office_preview");
  assert.ok(prewarmTool, "prewarm_office_preview must be registered");
  assert.ok(prewarmTool._meta.ui.visibility.includes("model"));

  // 4. UI resource read & strict CSP check
  const resRead = await client.request("resources/read", { uri: "ui://office-preview/app.html" });
  const item = resRead.result.contents[0];
  assert.equal(item.mimeType, "text/html;profile=mcp-app");
  assert.ok(!/<script[^>]+src=/i.test(item.text), "Must not contain external script tags");
  assert.ok(!/<link[^>]+rel="stylesheet"/i.test(item.text), "Must not contain external stylesheets");

  // 5. Non-ASCII Chinese path via percent-encoded file:// URI + XML entity non-double-decode
  const encodedUri = pathToFileURL(fixtures.docxPath).href;
  const docxOutline = await client.request("tools/call", {
    name: "extract_office_outline",
    arguments: { path: encodedUri }
  });
  assert.equal(docxOutline.result.structuredContent.headings[0].text, "Architecture &lt;Spec&gt;");

  // 6. XLSX rels-resolved sheet path + sparse header column C1 + entity decode
  const xlsxOutline = await client.request("tools/call", {
    name: "extract_office_outline",
    arguments: { path: fixtures.xlsxPath }
  });
  assert.equal(xlsxOutline.result.structuredContent.sheets[0].name, "Q4 & Summary");
  assert.deepEqual(xlsxOutline.result.structuredContent.sheets[0].headers, ["Module", "", "Score"]);

  // 7. PPTX presentation.xml sldIdLst order + rels-mapped notes
  const pptxOutline = await client.request("tools/call", {
    name: "extract_office_outline",
    arguments: { path: fixtures.pptxPath }
  });
  assert.equal(pptxOutline.result.structuredContent.slideCount, 2);
  assert.equal(pptxOutline.result.structuredContent.slides[0].title, "First Visual Slide");
  assert.equal(pptxOutline.result.structuredContent.slides[0].notes, "Mapped Speaker Note");
  assert.equal(pptxOutline.result.structuredContent.slides[1].title, "Second Visual Slide");

  // 8. CSV RFC-4180 quoted header parsing
  const csvOutline = await client.request("tools/call", {
    name: "extract_office_outline",
    arguments: { path: fixtures.csvPath }
  });
  assert.deepEqual(csvOutline.result.structuredContent.headers, ["Col, A", "Col B"]);
  assert.equal(csvOutline.result.structuredContent.rowCount, 3);

  // 9. Legacy .xls returns friendly unsupported error
  const xlsRes = await client.request("tools/call", {
    name: "preview_office_file",
    arguments: { path: fixtures.xlsPath }
  });
  assert.equal(xlsRes.result.isError, true);
  assert.ok(xlsRes.result.content[0].text.includes("Legacy binary .xls"));

  // 10. Preferences persistence (zoom + paperMode + linkClickAction)
  const prefRes = await client.request("tools/call", {
    name: "app_update_preferences",
    arguments: { paperMode: false, zoom: 130, linkClickAction: "local_app" }
  });
  assert.equal(prefRes.result.structuredContent.preferences.paperMode, false);
  assert.equal(prefRes.result.structuredContent.preferences.zoom, 130);
  assert.equal(prefRes.result.structuredContent.preferences.linkClickAction, "local_app");

  const viewerCheck = await client.request("tools/call", {
    name: "open_office_file_viewer",
    arguments: {
      file: { name: "报告.docx", resourceUri: "antigravity-file://id/test.docx" }
    }
  });
  assert.equal(viewerCheck.result.structuredContent.preferences.linkClickAction, "local_app");
  assert.equal(viewerCheck.result.structuredContent.launchedLocally, true);
  assert.equal(viewerCheck.result.structuredContent.localFile.path, fixtures.docxPath);

  // prewarm_office_preview skips when linkClickAction is local_app
  const prewarmSkip = await client.request("tools/call", {
    name: "prewarm_office_preview",
    arguments: { path: fixtures.docxPath }
  });
  assert.equal(prewarmSkip.result.structuredContent.skipped, true);

  // Switch back to preview mode and verify non-blocking prewarm (< 100ms return)
  await client.request("tools/call", {
    name: "app_update_preferences",
    arguments: { linkClickAction: "preview" }
  });
  const tPre = Date.now();
  const prewarmOk = await client.request("tools/call", {
    name: "prewarm_office_preview",
    arguments: { path: fixtures.docxPath }
  });
  assert.ok(Date.now() - tPre < 200, "prewarm_office_preview must be non-blocking");
  assert.equal(prewarmOk.result.structuredContent.queued, true);

  // 11. Chunk read & multi-chunk reassembly (~1.25 MB)
  const chunkRes = await client.request("tools/call", {
    name: "app_read_file_chunk",
    arguments: { path: fixtures.docxPath, offset: 0, length: 4096 }
  });
  assert.ok(chunkRes.result.structuredContent.bytesRead > 0);
  assert.equal(chunkRes.result.structuredContent.eof, true);

  const assembled = Buffer.alloc(fixtures.bigBuf.length);
  let offset = 0;
  let chunksCount = 0;
  while (true) {
    const c = await client.request("tools/call", {
      name: "app_read_file_chunk",
      arguments: { path: fixtures.bigDocxPath, offset, length: 524288 }
    });
    const sc = c.result.structuredContent;
    const part = Buffer.from(sc.base64, "base64");
    part.copy(assembled, offset);
    offset += sc.bytesRead;
    chunksCount++;
    if (sc.eof || sc.bytesRead === 0) break;
  }
  assert.equal(chunksCount, 3);
  assert.equal(offset, fixtures.bigBuf.length);
  assert.ok(assembled.equals(fixtures.bigBuf), "Multi-chunk bytes must match original");

  // 12. Local file locator (remembers parent root from step 5 and rejects non-Office names)
  const locOk = await client.request("tools/call", {
    name: "app_locate_file_by_name",
    arguments: { name: "报告.docx" }
  });
  assert.ok(
    locOk.result.structuredContent.matches.some((m) => m.path === fixtures.docxPath),
    "Should locate Chinese-named docx via remembered root"
  );
  const locReject = await client.request("tools/call", {
    name: "app_locate_file_by_name",
    arguments: { name: "secret.txt" }
  });
  assert.equal(locReject.result.isError, true);

  // 13. Native layout view + batch page PNG + cache hit + path traversal rejection
  const badRender = await client.request("tools/call", {
    name: "app_render_native_pages",
    arguments: { cacheId: "../etc", pages: [1] }
  });
  assert.equal(badRender.result.isError, true);

  const prep1 = await client.request("tools/call", {
    name: "app_prepare_native_view",
    arguments: { path: fixtures.docxPath }
  });
  const prepSc = prep1.result.structuredContent;
  assert.ok(typeof prepSc.supported === "boolean");
  if (prepSc.supported) {
    assert.ok(prepSc.pageCount >= 1);
    assert.equal(prepSc.pages.length, prepSc.pageCount);
    assert.ok(prepSc.initialPages["1"], "Page 1 base64 should be returned");
    const pngHdr = Buffer.from(prepSc.initialPages["1"], "base64").subarray(0, 4);
    assert.deepEqual([...pngHdr], [0x89, 0x50, 0x4e, 0x47], "Must be valid PNG header");

    const batchRes = await client.request("tools/call", {
      name: "app_render_native_pages",
      arguments: { cacheId: prepSc.cacheId, pages: [1], scale: 1.75 }
    });
    assert.equal(batchRes.result.structuredContent.rendered.length, 1);

    const tCache = Date.now();
    const prep2 = await client.request("tools/call", {
      name: "app_prepare_native_view",
      arguments: { path: fixtures.docxPath }
    });
    assert.equal(prep2.result.structuredContent.cached, true);
    assert.ok(Date.now() - tCache < 600, "Second call in session should hit session PDF fast");

    // 14. Annotation snapshot save + annotation:// resource read + security guards
    const valid1x1Png =
      "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mNkYAAAAAYAAjCB0C8AAAAASUVORK5CYII=";
    const annSave = await client.request("tools/call", {
      name: "app_save_annotation_snapshot",
      arguments: { cacheId: prepSc.cacheId, id: "ann-1", base64: valid1x1Png }
    });
    assert.equal(annSave.result.structuredContent.uri, `annotation://${prepSc.cacheId}/ann-1.png`);

    const annRead = await client.request("resources/read", {
      uri: `annotation://${prepSc.cacheId}/ann-1.png`
    });
    assert.equal(annRead.result.contents[0].mimeType, "image/png");
    assert.equal(annRead.result.contents[0].blob, valid1x1Png);

    const annBadPng = await client.request("tools/call", {
      name: "app_save_annotation_snapshot",
      arguments: { cacheId: prepSc.cacheId, id: "ann-2", base64: Buffer.from("notpng").toString("base64") }
    });
    assert.equal(annBadPng.result.isError, true);
  }

  // 15. Security guard on app_open_in_native_app & invalid annotation URI
  const rendererSrc = fs.readFileSync(path.join(rootDir, "scripts", "native-renderer.mjs"), "utf8");
  assert.ok(!rendererSrc.includes("Start-Process -LiteralPath"), "PowerShell 5.1 Start-Process lacks -LiteralPath");
  const exePath = path.join(fixtures.tmpDir, "danger.exe");
  fs.writeFileSync(exePath, "MZ");
  const openExeReject = await client.request("tools/call", {
    name: "app_open_in_native_app",
    arguments: { path: exePath }
  });
  assert.equal(openExeReject.result.isError, true);

  const badAnnRead = await client.request("resources/read", {
    uri: "annotation://bad/../id.png"
  });
  assert.ok(badAnnRead.error || badAnnRead.result?.isError);

  // 16. LRU cache pruning unit test
  const pruneRoot = path.join(fixtures.tmpDir, "prune-test");
  fs.mkdirSync(pruneRoot, { recursive: true });
  for (let k = 1; k <= 4; k++) {
    const sub = path.join(pruneRoot, `item-${k}`);
    fs.mkdirSync(sub);
    fs.writeFileSync(
      path.join(sub, "meta.json"),
      JSON.stringify({ lastAccessedMs: k * 1000 })
    );
  }
  pruneNativeCache(pruneRoot, 2, 100 * 1024 * 1024);
  const remaining = fs.readdirSync(pruneRoot).sort();
  assert.deepEqual(remaining, ["item-3", "item-4"]);

  console.log("All MCP Server & Parser E2E tests passed!");
} finally {
  const sessionTmpDir = path.join(os.tmpdir(), `agy-office-preview-${client.pid}`);
  await client.closeGracefully();
  assert.equal(fs.existsSync(sessionTmpDir), false, "Session temp folder must be cleaned on exit");
  fs.rmSync(fixtures.tmpDir, { recursive: true, force: true });
}
