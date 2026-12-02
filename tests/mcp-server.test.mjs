/**
 * End-to-end automated test suite for `dist/server.mjs` over MCP JSON-RPC stdio.
 * Runs cleanly via `npm test` (zero third-party test runner required).
 */

import assert from "node:assert/strict";
import path from "node:path";
import { spawn } from "node:child_process";
import { fileURLToPath } from "node:url";

const __dirname = path.dirname(fileURLToPath(import.meta.url));
const rootDir = path.resolve(__dirname, "..");
const serverPath = path.join(rootDir, "dist", "server.mjs");
const examplesDir = path.join(rootDir, "examples");

function startMcpClient() {
  const proc = spawn(process.execPath, [serverPath], {
    cwd: rootDir,
    stdio: ["pipe", "pipe", "pipe"]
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
    request(method, params = {}) {
      const id = nextId++;
      return new Promise((resolve) => {
        waiters.set(id, resolve);
        proc.stdin.write(JSON.stringify({ jsonrpc: "2.0", id, method, params }) + "\n");
      });
    },
    close() {
      proc.stdin.end();
      proc.kill();
    }
  };
}

const client = startMcpClient();
try {
  // 1. Initialize handshake
  const initRes = await client.request("initialize", {
    protocolVersion: "2025-03-26",
    capabilities: {},
    clientInfo: { name: "test-suite", version: "1.0.0" }
  });
  assert.equal(initRes.result.serverInfo.name, "office-preview");
  assert.ok(initRes.result.capabilities.resources, "Must advertise resources capability");

  // 2. Tools list & Antigravity entrypoint metadata
  const toolsRes = await client.request("tools/list");
  assert.equal(toolsRes.result.tools.length, 8);

  const fileViewerTool = toolsRes.result.tools.find((t) => t.name === "open_office_file_viewer");
  assert.ok(fileViewerTool, "open_office_file_viewer tool must exist");
  assert.equal(
    fileViewerTool._meta["com.google.antigravity/ui"].entrypoints[0].type,
    "file"
  );
  assert.ok(
    fileViewerTool._meta["com.google.antigravity/ui"].entrypoints[0].extensions.includes(".docx")
  );

  const previewTool = toolsRes.result.tools.find((t) => t.name === "preview_office_file");
  assert.ok(previewTool, "preview_office_file tool must exist");
  assert.equal(previewTool._meta.ui.resourceUri, "ui://office-preview/app.html");
  assert.equal(
    previewTool._meta["com.google.antigravity/ui"].entrypoints[0].type,
    "aux_pane"
  );

  // 2b. Host-invoked file viewer tool response
  const fvRes = await client.request("tools/call", {
    name: "open_office_file_viewer",
    arguments: {
      file: {
        name: "sample-report.docx",
        resourceUri: "antigravity-file://test-uuid/sample-report.docx"
      }
    }
  });
  assert.equal(fvRes.result.structuredContent.mode, "antigravity_file");
  assert.equal(fvRes.result.structuredContent.file.format, "docx");
  assert.equal(
    fvRes.result.structuredContent.file.resourceUri,
    "antigravity-file://test-uuid/sample-report.docx"
  );

  // 3. UI resource read
  const resRead = await client.request("resources/read", {
    uri: "ui://office-preview/app.html"
  });
  const item = resRead.result.contents[0];
  assert.equal(item.mimeType, "text/html;profile=mcp-app");
  assert.ok(item.text.includes("Antigravity Office"), "HTML must contain app markup");
  assert.ok(Buffer.byteLength(item.text, "utf8") < 10 * 1024 * 1024, "Under 10 MiB limit");

  // 4. Outline extraction on sample .docx, .xlsx, .pptx
  const docxOutline = await client.request("tools/call", {
    name: "extract_office_outline",
    arguments: { path: path.join(examplesDir, "sample-report.docx") }
  });
  assert.equal(docxOutline.result.structuredContent.format, "docx");
  assert.ok(docxOutline.result.structuredContent.headings.length >= 1);

  const xlsxOutline = await client.request("tools/call", {
    name: "extract_office_outline",
    arguments: { path: path.join(examplesDir, "sample-metrics.xlsx") }
  });
  assert.equal(xlsxOutline.result.structuredContent.sheets[0].name, "Q4 Metrics");

  const pptxOutline = await client.request("tools/call", {
    name: "extract_office_outline",
    arguments: { path: path.join(examplesDir, "sample-deck.pptx") }
  });
  assert.equal(pptxOutline.result.structuredContent.slideCount, 1);

  // 5. Chunked binary streaming
  const chunkRes = await client.request("tools/call", {
    name: "app_read_file_chunk",
    arguments: {
      path: path.join(examplesDir, "sample-report.docx"),
      offset: 0,
      length: 1024
    }
  });
  assert.ok(chunkRes.result.structuredContent.bytesRead > 0);
  assert.ok(chunkRes.result.structuredContent.base64.length > 0);

  console.log("All MCP Server & Office Parser tests passed!");
} finally {
  client.close();
}
