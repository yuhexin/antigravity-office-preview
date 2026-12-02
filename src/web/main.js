/**
 * Main Application Controller for Antigravity Office & Document Preview
 */

import { McpAppBridge } from "./bridge.js";
import { base64ToUint8Array } from "./zip.js";
import { renderDocx } from "./parsers/docx.js";
import { renderSpreadsheet } from "./parsers/xlsx.js";
import { renderPptx } from "./parsers/pptx.js";
import { renderPdf } from "./parsers/pdf.js";

const bridge = new McpAppBridge({ name: "office-preview", version: "1.0.0" });

const state = {
  currentFile: null,
  loadedResourceUri: "",
  loadingResourceUri: "",
  isFileViewerMode: false,
  workspaceDir: "",
  workspaceFiles: [],
  recentFiles: [],
  outline: [],
  drawerTab: "outline",
  drawerOpen: false,
  paperMode: true,
  zoom: 100,
  selectedContext: null,
  activeViewer: null,
  watchTimer: null
};

const els = {
  btnSidebar: document.getElementById("btn-sidebar"),
  fileBadge: document.getElementById("file-badge"),
  extPill: document.getElementById("ext-pill"),
  fileTitle: document.getElementById("file-title"),
  searchInput: document.getElementById("search-input"),
  btnPaper: document.getElementById("btn-paper"),
  btnZoomOut: document.getElementById("btn-zoom-out"),
  btnZoomReset: document.getElementById("btn-zoom-reset"),
  btnZoomIn: document.getElementById("btn-zoom-in"),
  btnRefresh: document.getElementById("btn-refresh"),
  sideDrawer: document.getElementById("side-drawer"),
  tabFiles: document.getElementById("tab-files"),
  tabOutline: document.getElementById("tab-outline"),
  drawerList: document.getElementById("drawer-list"),
  stage: document.getElementById("viewer-stage"),
  selectionBar: document.getElementById("selection-bar"),
  selectionLabel: document.getElementById("selection-label"),
  btnAttachContext: document.getElementById("btn-attach-context"),
  btnAskAi: document.getElementById("btn-ask-ai"),
  toast: document.getElementById("toast")
};

let toastTimer = null;
function showToast(msg) {
  els.toast.textContent = msg;
  els.toast.classList.add("visible");
  clearTimeout(toastTimer);
  toastTimer = setTimeout(() => els.toast.classList.remove("visible"), 2600);
}

function applyVisualPrefs() {
  document.documentElement.setAttribute("data-paper", state.paperMode ? "true" : "false");
  els.btnPaper.classList.toggle("active", state.paperMode);
  els.btnZoomReset.textContent = `${state.zoom}%`;
  const page = els.stage.querySelector(".docx-page, .pptx-slide-card");
  if (page) {
    page.style.zoom = `${state.zoom}%`;
  }
}

function setSelectionPayload(payload) {
  state.selectedContext = payload;
  const canAttach = Boolean(
    payload && (bridge.hostCapabilities?.updateModelContext || bridge.hostCapabilities?.message || bridge.standalone)
  );
  els.selectionBar.classList.toggle("hidden", !canAttach);
  if (payload) {
    els.selectionLabel.textContent = `Selected: ${payload.label}`;
  }
}

// Listen for text selection in Word / PPT / PDF views
document.addEventListener("selectionchange", () => {
  if (state.currentFile?.format === "xlsx" || state.currentFile?.format === "csv") return;
  const sel = window.getSelection();
  const txt = (sel?.toString() || "").trim();
  if (txt.length >= 4 && state.currentFile) {
    setSelectionPayload({
      label: `${txt.slice(0, 38)}${txt.length > 38 ? "…" : ""}`,
      markdown: `> Excerpt from \`${state.currentFile.name}\`:\n>\n> ${txt.replace(/\n/g, "\n> ")}`
    });
  }
});

function renderDrawer() {
  els.sideDrawer.classList.toggle("hidden", !state.drawerOpen);
  els.btnSidebar.classList.toggle("active", state.drawerOpen);
  els.tabFiles.style.display = state.isFileViewerMode ? "none" : "";
  if (state.isFileViewerMode && state.drawerTab !== "outline") {
    state.drawerTab = "outline";
  }
  els.tabFiles.classList.toggle("active", state.drawerTab === "files");
  els.tabOutline.classList.toggle("active", state.drawerTab === "outline");

  els.drawerList.innerHTML = "";

  if (state.drawerTab === "outline") {
    if (!state.outline.length) {
      const empty = document.createElement("div");
      empty.style.padding = "12px 8px";
      empty.style.color = "var(--text-secondary)";
      empty.textContent = "No headings or sections detected.";
      els.drawerList.appendChild(empty);
      return;
    }
    for (const item of state.outline) {
      const btn = document.createElement("button");
      btn.className = "drawer-item";
      btn.style.paddingLeft = `${8 + ((item.level || 1) - 1) * 12}px`;
      const span = document.createElement("span");
      span.className = "name";
      span.textContent = item.text;
      btn.appendChild(span);
      btn.onclick = () => {
        if (item.onSelect) {
          item.onSelect();
        } else if (item.id) {
          document.getElementById(item.id)?.scrollIntoView({ behavior: "smooth" });
        }
      };
      els.drawerList.appendChild(btn);
    }
    return;
  }

  // Files tab
  const combined = [...state.workspaceFiles];
  for (const rf of state.recentFiles) {
    if (!combined.some((w) => w.path === rf.path)) combined.push(rf);
  }

  if (!combined.length) {
    const empty = document.createElement("div");
    empty.style.padding = "12px 8px";
    empty.style.color = "var(--text-secondary)";
    empty.textContent = "No Office files in workspace yet. Drag & drop any file into the viewer.";
    els.drawerList.appendChild(empty);
    return;
  }

  for (const f of combined) {
    const btn = document.createElement("button");
    btn.className = `drawer-item${state.currentFile?.path === f.path ? " active" : ""}`;
    const pill = document.createElement("span");
    pill.className = `ext-pill ext-${f.format || "docx"}`;
    pill.style.fontSize = "9px";
    pill.style.padding = "1px 4px";
    pill.style.borderRadius = "3px";
    pill.style.color = "#fff";
    pill.textContent = (f.format || "doc").toUpperCase();

    const nameSpan = document.createElement("span");
    nameSpan.className = "name";
    nameSpan.textContent = f.name;
    nameSpan.title = f.path;

    btn.appendChild(pill);
    btn.appendChild(nameSpan);
    btn.onclick = () => openRemotePath(f.path);
    els.drawerList.appendChild(btn);
  }
}

async function fetchFullBytesFromServer(pathStr, inlineB64 = null) {
  if (inlineB64) {
    return base64ToUint8Array(inlineB64);
  }
  const chunks = [];
  let offset = 0;
  let total = 0;
  while (true) {
    const res = await bridge.callServerTool("app_read_file_chunk", {
      path: pathStr,
      offset,
      length: 524288
    });
    const sc = res?.structuredContent;
    if (!sc || typeof sc.base64 !== "string") {
      throw new Error("Failed to stream document bytes from MCP server.");
    }
    const part = base64ToUint8Array(sc.base64);
    chunks.push(part);
    total += part.byteLength;
    offset += sc.bytesRead;
    if (sc.eof || sc.bytesRead === 0) break;
  }
  const merged = new Uint8Array(total);
  let pos = 0;
  for (const c of chunks) {
    merged.set(c, pos);
    pos += c.byteLength;
  }
  return merged;
}

async function renderDocumentBytes(bytes, fileMeta, focus = {}) {
  state.activeViewer?.dispose?.();
  state.activeViewer = null;
  setSelectionPayload(null);

  state.currentFile = fileMeta;
  els.fileBadge.style.display = "inline-flex";
  els.extPill.className = `ext-pill ext-${fileMeta.format}`;
  els.extPill.textContent = fileMeta.format.toUpperCase();
  els.fileTitle.textContent = fileMeta.name;
  els.fileTitle.title = fileMeta.path || fileMeta.name;

  const fmt = fileMeta.format;
  let viewer;
  if (fmt === "docx") {
    viewer = await renderDocx(bytes, els.stage);
  } else if (fmt === "xlsx" || fmt === "csv") {
    viewer = await renderSpreadsheet(bytes, fmt, fileMeta.name, els.stage, {
      initialSheet: focus.sheet,
      onSelectionChange: (sel) => setSelectionPayload(sel)
    });
  } else if (fmt === "pptx") {
    viewer = await renderPptx(bytes, els.stage, { initialSlide: focus.slide });
  } else if (fmt === "pdf") {
    viewer = await renderPdf(bytes, fileMeta, els.stage, bridge);
  } else {
    throw new Error(`Unsupported format: ${fmt}`);
  }

  state.activeViewer = viewer;
  state.outline = viewer.outline || [];
  applyVisualPrefs();
  renderDrawer();
  startLiveWatcher();
}

async function openRemotePath(filePath, focus = {}) {
  if (bridge.standalone) return;
  try {
    els.stage.innerHTML = `<div style="padding:32px;text-align:center;color:var(--text-secondary);">Loading ${filePath}…</div>`;
    const res = await bridge.callServerTool("preview_office_file", {
      path: filePath,
      ...(focus.sheet ? { sheet: focus.sheet } : {}),
      ...(focus.slide ? { slide: focus.slide } : {})
    });
    if (res?.structuredContent) {
      await handleStructuredResult(res.structuredContent);
    }
  } catch (err) {
    showToast(err.message || "Failed to open file");
  }
}

async function handleLocalDroppedFile(file) {
  const ext = (file.name.split(".").pop() || "").toLowerCase();
  const map = {
    docx: "docx",
    xlsx: "xlsx",
    xls: "xlsx",
    csv: "csv",
    tsv: "csv",
    pptx: "pptx",
    pdf: "pdf"
  };
  const format = map[ext];
  if (!format) {
    showToast(`Unsupported file: .${ext}`);
    return;
  }
  const buf = new Uint8Array(await file.arrayBuffer());
  await renderDocumentBytes(buf, {
    path: "",
    name: file.name,
    format,
    size: file.size,
    mtimeMs: file.lastModified
  });
}

function renderBrowserHome() {
  els.fileBadge.style.display = "none";
  const home = document.createElement("div");
  home.className = "home-screen";

  home.innerHTML = `
    <h2 style="margin:0 0 6px;font-size:17px;">Antigravity Office & Document Preview</h2>
    <p style="margin:0 0 16px;color:var(--text-secondary);">
      100% offline sandboxed viewer for <strong>.docx</strong>, <strong>.xlsx</strong>, <strong>.csv</strong>, <strong>.pptx</strong>, and <strong>.pdf</strong>.
    </p>
    <div class="path-bar">
      <input id="home-path-input" class="path-input" placeholder="Paste local file path (e.g. D:\\report.docx or ~/metrics.xlsx)…" />
      <button id="home-open-btn" class="btn btn-primary">Open File</button>
    </div>
    <div id="home-drop-zone" class="drop-zone">
      <div style="font-weight:600;margin-bottom:4px;">Drop any Office or PDF file here, or click to browse</div>
      <div style="font-size:11.5px;color:var(--text-secondary);">Zero cloud upload — parsed locally inside isolated iframe</div>
      <input id="home-file-picker" type="file" accept=".docx,.xlsx,.xls,.csv,.tsv,.pptx,.pdf" style="display:none;" />
    </div>
    <div id="home-quick-list"></div>
  `;

  els.stage.innerHTML = "";
  els.stage.appendChild(home);

  const pathInput = home.querySelector("#home-path-input");
  const openBtn = home.querySelector("#home-open-btn");
  const dropZone = home.querySelector("#home-drop-zone");
  const picker = home.querySelector("#home-file-picker");
  const quickList = home.querySelector("#home-quick-list");

  openBtn.onclick = () => {
    const v = pathInput.value.trim();
    if (v) openRemotePath(v);
  };
  pathInput.addEventListener("keydown", (e) => {
    if (e.key === "Enter" && pathInput.value.trim()) openRemotePath(pathInput.value.trim());
  });

  dropZone.onclick = () => picker.click();
  picker.onchange = () => {
    if (picker.files?.[0]) handleLocalDroppedFile(picker.files[0]);
  };

  const items = state.workspaceFiles.length ? state.workspaceFiles : state.recentFiles;
  if (items.length) {
    const hdr = document.createElement("div");
    hdr.style.fontWeight = "600";
    hdr.style.marginBottom = "6px";
    hdr.textContent = state.workspaceFiles.length ? "Workspace Documents" : "Recently Opened";
    quickList.appendChild(hdr);

    for (const item of items.slice(0, 10)) {
      const row = document.createElement("button");
      row.className = "drawer-item";
      row.innerHTML = `<span class="ext-pill ext-${item.format}" style="font-size:9px;padding:1px 5px;border-radius:3px;color:#fff;">${item.format.toUpperCase()}</span><span class="name">${item.name}</span><span style="color:var(--text-tertiary);font-size:11px;">${(item.size / 1024).toFixed(1)} KB</span>`;
      row.onclick = () => openRemotePath(item.path);
      quickList.appendChild(row);
    }
  }
}

function inferFormatFromName(fileName = "") {
  const ext = (String(fileName).split(".").pop() || "").toLowerCase();
  const map = {
    docx: "docx",
    xlsx: "xlsx",
    xls: "xlsx",
    csv: "csv",
    tsv: "csv",
    pptx: "pptx",
    pdf: "pdf"
  };
  return map[ext] || "docx";
}

async function openAntigravityFileResource(fileObj) {
  const resourceUri = fileObj?.resourceUri || "";
  const fileName = fileObj?.name || "Document";
  if (!resourceUri) return;
  if (state.loadedResourceUri === resourceUri || state.loadingResourceUri === resourceUri) {
    return;
  }
  state.loadingResourceUri = resourceUri;
  state.isFileViewerMode = true;
  state.drawerTab = "outline";
  els.stage.innerHTML = `<div style="padding:32px;text-align:center;color:var(--text-secondary);">Rendering ${fileName}…</div>`;

  try {
    const res = await bridge.readHostResource(resourceUri);
    const item = Array.isArray(res?.contents) ? res.contents[0] : res;
    if (!item) {
      throw new Error("Empty resource response from host.");
    }
    let bytes;
    if (typeof item.blob === "string" && item.blob.length > 0) {
      bytes = base64ToUint8Array(item.blob);
    } else if (typeof item.text === "string") {
      bytes = new TextEncoder().encode(item.text);
    } else {
      throw new Error("Resource did not contain binary blob or text content.");
    }

    const format =
      fileObj.format && fileObj.format !== "unknown"
        ? fileObj.format
        : inferFormatFromName(fileName);

    state.loadedResourceUri = resourceUri;
    await renderDocumentBytes(bytes, {
      path: "",
      uri: resourceUri,
      name: fileName,
      format,
      size: bytes.byteLength,
      mtimeMs: Date.now()
    });
  } catch (err) {
    state.loadedResourceUri = "";
    els.stage.innerHTML = `<div style="padding:24px;color:#ef4444;">Failed to load ${fileName}: ${err.message || err}</div>`;
  } finally {
    state.loadingResourceUri = "";
  }
}

async function handleStructuredResult(sc) {
  if (!sc) return;
  if (Array.isArray(sc.workspaceFiles)) state.workspaceFiles = sc.workspaceFiles;
  if (Array.isArray(sc.recentFiles)) state.recentFiles = sc.recentFiles;
  if (sc.preferences) {
    if (typeof sc.preferences.paperMode === "boolean") state.paperMode = sc.preferences.paperMode;
    if (typeof sc.preferences.zoom === "number") state.zoom = sc.preferences.zoom;
  }

  if (sc.mode === "antigravity_file" && sc.file?.resourceUri) {
    await openAntigravityFileResource(sc.file);
    return;
  }

  state.isFileViewerMode = false;
  if (sc.mode === "document" && sc.file) {
    const bytes = await fetchFullBytesFromServer(sc.file.path, sc.file.inlineBase64);
    await renderDocumentBytes(bytes, sc.file, sc.focus || {});
  } else {
    state.drawerTab = "files";
    state.drawerOpen = state.workspaceFiles.length > 0;
    renderDrawer();
    renderBrowserHome();
  }
}

function startLiveWatcher() {
  clearInterval(state.watchTimer);
  if (!state.currentFile?.path || bridge.standalone) return;

  state.watchTimer = setInterval(async () => {
    try {
      const res = await bridge.callServerTool("app_stat_file", {
        path: state.currentFile.path
      });
      const st = res?.structuredContent;
      if (st?.exists && st.mtimeMs && st.mtimeMs > state.currentFile.mtimeMs) {
        const bytes = await fetchFullBytesFromServer(state.currentFile.path, null);
        await renderDocumentBytes(bytes, {
          ...state.currentFile,
          size: st.size,
          mtimeMs: st.mtimeMs
        });
        showToast("Auto-reloaded latest AI edits");
      }
    } catch {
      // Ignore transient stat error
    }
  }, 2800);
}

// Global drag & drop anywhere on stage
window.addEventListener("dragover", (e) => e.preventDefault());
window.addEventListener("drop", (e) => {
  e.preventDefault();
  if (e.dataTransfer?.files?.[0]) {
    handleLocalDroppedFile(e.dataTransfer.files[0]);
  }
});

// Toolbar bindings
els.btnSidebar.onclick = () => {
  state.drawerOpen = !state.drawerOpen;
  renderDrawer();
};
els.tabFiles.onclick = () => {
  state.drawerTab = "files";
  renderDrawer();
};
els.tabOutline.onclick = () => {
  state.drawerTab = "outline";
  renderDrawer();
};
els.btnPaper.onclick = () => {
  state.paperMode = !state.paperMode;
  applyVisualPrefs();
  if (!bridge.standalone) {
    bridge.callServerTool("app_update_preferences", { paperMode: state.paperMode }).catch(() => {});
  }
};
els.btnZoomOut.onclick = () => {
  state.zoom = Math.max(60, state.zoom - 10);
  applyVisualPrefs();
};
els.btnZoomIn.onclick = () => {
  state.zoom = Math.min(180, state.zoom + 10);
  applyVisualPrefs();
};
els.btnZoomReset.onclick = () => {
  state.zoom = 100;
  applyVisualPrefs();
};
els.btnRefresh.onclick = () => {
  if (state.loadedResourceUri && state.currentFile) {
    const prevUri = state.loadedResourceUri;
    state.loadedResourceUri = "";
    openAntigravityFileResource({
      name: state.currentFile.name,
      resourceUri: prevUri,
      format: state.currentFile.format
    });
  } else if (state.currentFile?.path) {
    openRemotePath(state.currentFile.path);
  }
};

els.searchInput.addEventListener("input", () => {
  const q = els.searchInput.value;
  if (state.activeViewer?.setFilter) {
    state.activeViewer.setFilter(q);
  }
});

els.btnAttachContext.onclick = async () => {
  if (!state.selectedContext) return;
  try {
    await bridge.updateModelContext(state.selectedContext.markdown, {
      file: state.currentFile?.path,
      label: state.selectedContext.label
    });
    showToast("Attached selection to your next chat message");
  } catch (err) {
    showToast(err.message || "Context attachment unavailable");
  }
};

els.btnAskAi.onclick = async () => {
  if (!state.selectedContext) return;
  try {
    await bridge.sendMessage(
      `${state.selectedContext.markdown}\n\nPlease analyze or summarize this selected section.`
    );
    showToast("Sent selection to conversation");
  } catch (err) {
    showToast(err.message || "Direct message unavailable on this surface");
  }
};

// Register MCP App handlers BEFORE connect() per official guideline
bridge.ontoolinput = ({ arguments: args }) => {
  if (args?.file?.resourceUri) {
    openAntigravityFileResource(args.file);
    return;
  }
  if (args?.path) {
    els.stage.innerHTML = `<div style="padding:32px;text-align:center;color:var(--text-secondary);">Opening ${args.path}…</div>`;
  }
};

bridge.ontoolresult = (result) => {
  if (result?.structuredContent) {
    handleStructuredResult(result.structuredContent).catch((err) => {
      els.stage.innerHTML = `<div style="padding:24px;color:#ef4444;">Failed to render document: ${err.message}</div>`;
    });
  }
};

(async () => {
  renderBrowserHome();
  await bridge.connect();
  applyVisualPrefs();
})();
