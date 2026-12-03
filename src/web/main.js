/**
 * Main Application Controller for Antigravity Office & Document Preview
 */

import { McpAppBridge } from "./bridge.js";
import { base64ToUint8Array } from "./zip.js";
import { renderDocx } from "./parsers/docx.js";
import { renderSpreadsheet } from "./parsers/xlsx.js";
import { renderPptx } from "./parsers/pptx.js";
import { renderPdf } from "./parsers/pdf.js";
import { renderNativePagesView } from "./parsers/native.js";

const bridge = new McpAppBridge({ name: "office-preview", version: "1.1.0" });

const ENGINE_BADGE_MAP = {
  "ms-office": "MS Office",
  libreoffice: "LibreOffice",
  "native-pdf": "PDF Engine"
};

let renderSeq = 0;

const state = {
  currentFile: null,
  loadedResourceUri: "",
  loadingResourceUri: "",
  failedResourceUri: "",
  handledLocalLaunchUri: "",
  pendingFileObj: null,
  pendingFileTimer: null,
  lastFileObj: null,
  isFileViewerMode: false,
  workspaceDir: "",
  workspaceFiles: [],
  recentFiles: [],
  outline: [],
  drawerTab: "outline",
  drawerOpen: false,
  paperMode: true,
  zoom: 100,
  viewMode: "auto",
  linkClickAction: "preview",
  activeMode: "web",
  activeEngine: "",
  cachedWebBytes: null,
  cachedWebBytesKey: "",
  lastFocus: {},
  selectedContext: null,
  activeViewer: null,
  watchTimer: null
};

const els = {
  appShell: document.querySelector(".app-shell"),
  toolbar: document.querySelector(".toolbar"),
  btnSidebar: document.getElementById("btn-sidebar"),
  fileBadge: document.getElementById("file-badge"),
  extPill: document.getElementById("ext-pill"),
  fileTitle: document.getElementById("file-title"),
  modeSwitch: document.getElementById("mode-switch"),
  btnModeNative: document.getElementById("btn-mode-native"),
  btnModeWeb: document.getElementById("btn-mode-web"),
  engineBadge: document.getElementById("engine-badge"),
  btnAnnotate: document.getElementById("btn-annotate"),
  annotateBadge: document.getElementById("annotate-badge"),
  btnOpenLocal: document.getElementById("btn-open-local"),
  searchBox: document.getElementById("search-box"),
  searchInput: document.getElementById("search-input"),
  searchCount: document.getElementById("search-count"),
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

function showStageMessage(text, isError = false) {
  const div = document.createElement("div");
  div.className = isError ? "error-msg" : "status-msg";
  div.textContent = text;
  els.stage.innerHTML = "";
  els.stage.appendChild(div);
}

let zoomSaveTimer = null;
function applyVisualPrefs(persistZoom = false) {
  document.documentElement.setAttribute("data-paper", state.paperMode ? "true" : "false");
  document.documentElement.style.setProperty("--doc-zoom", String(state.zoom / 100));
  els.btnPaper.classList.toggle("active", state.paperMode);
  els.btnZoomReset.textContent = `${state.zoom}%`;

  if (persistZoom && !bridge.standalone) {
    clearTimeout(zoomSaveTimer);
    zoomSaveTimer = setTimeout(() => {
      bridge.callServerTool("app_update_preferences", { zoom: state.zoom }).catch(() => {});
    }, 300);
  }
}

function setSelectionPayload(payload) {
  state.selectedContext = payload;
  const canAttach = Boolean(bridge.hostCapabilities?.updateModelContext || bridge.standalone);
  const canMessage = Boolean(bridge.hostCapabilities?.message || bridge.standalone);
  els.btnAttachContext.style.display = canAttach ? "" : "none";
  els.btnAskAi.style.display = canMessage ? "" : "none";

  const showBar = Boolean(payload && (canAttach || canMessage));
  els.selectionBar.classList.toggle("hidden", !showBar);
  if (payload) {
    els.selectionLabel.textContent = `Selected: ${payload.label}`;
  }
}

document.addEventListener("selectionchange", () => {
  if (state.currentFile?.format === "xlsx" || state.currentFile?.format === "csv") return;
  const activeEl = document.activeElement;
  if (activeEl && els.selectionBar.contains(activeEl)) return;

  const sel = window.getSelection();
  const txt = (sel?.toString() || "").trim();
  if (txt.length >= 4 && state.currentFile) {
    setSelectionPayload({
      label: `${txt.slice(0, 38)}${txt.length > 38 ? "…" : ""}`,
      markdown: `> Excerpt from \`${state.currentFile.name}\`:\n>\n> ${txt.replace(/\n/g, "\n> ")}`
    });
  } else if (state.selectedContext) {
    setSelectionPayload(null);
  }
});

function clearDomHighlights(root) {
  if (!root) return;
  const marks = root.querySelectorAll("mark.hl");
  for (const m of marks) {
    const parent = m.parentNode;
    if (!parent) continue;
    parent.replaceChild(document.createTextNode(m.textContent || ""), m);
    parent.normalize();
  }
}

function highlightDomMatches(root, query) {
  clearDomHighlights(root);
  const q = query.trim().toLowerCase();
  if (!root || !q) return 0;

  const walker = document.createTreeWalker(root, NodeFilter.SHOW_TEXT);
  const textNodes = [];
  let node;
  while ((node = walker.nextNode())) {
    if (!node.nodeValue || !node.nodeValue.toLowerCase().includes(q)) continue;
    const parentTag = node.parentElement?.tagName;
    if (parentTag === "SCRIPT" || parentTag === "STYLE" || parentTag === "MARK") continue;
    textNodes.push(node);
  }

  let hits = 0;
  let firstMark = null;
  for (const tNode of textNodes) {
    const text = tNode.nodeValue;
    const lower = text.toLowerCase();
    const frag = document.createDocumentFragment();
    let start = 0;
    let pos = lower.indexOf(q, start);
    while (pos >= 0) {
      if (pos > start) {
        frag.appendChild(document.createTextNode(text.slice(start, pos)));
      }
      const mark = document.createElement("mark");
      mark.className = "hl";
      mark.textContent = text.slice(pos, pos + q.length);
      if (!firstMark) firstMark = mark;
      frag.appendChild(mark);
      hits++;
      start = pos + q.length;
      pos = lower.indexOf(q, start);
    }
    if (start < text.length) {
      frag.appendChild(document.createTextNode(text.slice(start)));
    }
    tNode.parentNode?.replaceChild(frag, tNode);
  }

  firstMark?.scrollIntoView({ behavior: "smooth", block: "center" });
  return hits;
}

function applyActiveSearch() {
  const q = els.searchInput.value;
  if (!state.activeViewer) {
    els.searchCount.textContent = "";
    return;
  }
  state.activeViewer.beforeSearch?.(q);
  let hits = 0;
  if (typeof state.activeViewer.setFilter === "function") {
    hits = state.activeViewer.setFilter(q) || 0;
  } else if (state.activeViewer.searchRoot) {
    hits = highlightDomMatches(state.activeViewer.searchRoot, q);
  }
  els.searchCount.textContent = q.trim() ? `${hits}` : "";
}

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

function showStreamProgress(fileName, loadedBytes, totalBytes) {
  let card = els.stage.querySelector(".progress-wrap");
  if (!card) {
    card = document.createElement("div");
    card.className = "progress-wrap";

    const title = document.createElement("div");
    title.className = "progress-title";
    title.style.fontWeight = "600";

    const sub = document.createElement("div");
    sub.className = "progress-sub";
    sub.style.fontSize = "12px";
    sub.style.color = "var(--text-secondary)";
    sub.style.marginTop = "4px";

    const bar = document.createElement("div");
    bar.className = "progress-bar";
    const fill = document.createElement("div");
    fill.className = "progress-fill";
    bar.appendChild(fill);

    card.appendChild(title);
    card.appendChild(sub);
    card.appendChild(bar);
    els.stage.innerHTML = "";
    els.stage.appendChild(card);
  }
  const pct = totalBytes > 0 ? Math.min(100, Math.round((loadedBytes / totalBytes) * 100)) : 0;
  const loadedMb = (loadedBytes / (1024 * 1024)).toFixed(2);
  const totalMb = (totalBytes / (1024 * 1024)).toFixed(2);
  card.querySelector(".progress-title").textContent = `Loading ${fileName}…`;
  card.querySelector(".progress-sub").textContent =
    totalBytes > 0 ? `${loadedMb} / ${totalMb} MB (${pct}%)` : "Streaming from local disk…";
  card.querySelector(".progress-fill").style.width = `${pct}%`;
}

async function fetchFullBytesFromServer(pathStr, inlineB64 = null, onProgress = null) {
  if (inlineB64) {
    return base64ToUint8Array(inlineB64);
  }
  const CHUNK_LEN = 524288;
  const firstRes = await bridge.callServerTool("app_read_file_chunk", {
    path: pathStr,
    offset: 0,
    length: CHUNK_LEN
  });
  const firstSc = firstRes?.structuredContent;
  if (!firstSc || typeof firstSc.base64 !== "string") {
    throw new Error("Failed to stream document bytes from MCP server.");
  }

  const firstPart = base64ToUint8Array(firstSc.base64);
  const totalSize = typeof firstSc.totalSize === "number" ? firstSc.totalSize : firstPart.byteLength;
  const merged = new Uint8Array(totalSize);
  merged.set(firstPart, 0);

  let loadedBytes = firstPart.byteLength;
  onProgress?.(loadedBytes, totalSize);
  if (firstSc.eof || firstSc.bytesRead === 0 || loadedBytes >= totalSize) {
    return merged.subarray(0, loadedBytes);
  }

  const offsets = [];
  for (let off = firstSc.bytesRead; off < totalSize; off += CHUNK_LEN) {
    offsets.push(off);
  }

  let cursor = 0;
  const workerCount = Math.min(3, offsets.length);
  const workers = Array.from({ length: workerCount }, async () => {
    while (cursor < offsets.length) {
      const off = offsets[cursor++];
      const res = await bridge.callServerTool("app_read_file_chunk", {
        path: pathStr,
        offset: off,
        length: CHUNK_LEN
      });
      const sc = res?.structuredContent;
      if (!sc || typeof sc.base64 !== "string") {
        throw new Error(`Failed to stream chunk at offset ${off}.`);
      }
      const part = base64ToUint8Array(sc.base64);
      if (off + part.byteLength <= merged.byteLength) {
        merged.set(part, off);
      }
      loadedBytes += part.byteLength;
      onProgress?.(Math.min(loadedBytes, totalSize), totalSize);
    }
  });

  await Promise.all(workers);
  return merged;
}

function cleanupActiveViewer() {
  clearInterval(state.watchTimer);
  state.watchTimer = null;
  state.activeViewer?.dispose?.();
  state.activeViewer = null;
  setSelectionPayload(null);
}

function shouldPreferNative(format) {
  if (bridge.standalone || format === "csv") return false;
  if (state.viewMode === "native") return true;
  if (state.viewMode === "web") return false;
  return format === "docx" || format === "pptx" || format === "pdf";
}

function updateModeControls(format) {
  const showSwitch = Boolean(state.currentFile && format !== "csv" && !bridge.standalone);
  els.modeSwitch.classList.toggle("hidden", !showSwitch);
  els.btnModeNative.classList.toggle("active", state.activeMode === "native");
  els.btnModeWeb.classList.toggle("active", state.activeMode === "web");

  const showEngine = Boolean(
    showSwitch && state.activeMode === "native" && state.activeEngine
  );
  els.engineBadge.classList.toggle("hidden", !showEngine);
  if (showEngine) {
    els.engineBadge.textContent = ENGINE_BADGE_MAP[state.activeEngine] || state.activeEngine;
  }

  const showAnnotate = Boolean(state.currentFile && state.activeMode === "native");
  els.btnAnnotate.classList.toggle("hidden", !showAnnotate);
  if (!showAnnotate) {
    els.btnAnnotate.classList.remove("active");
    els.annotateBadge.classList.add("hidden");
  }

  const showOpenLocal = Boolean(state.currentFile?.path && !bridge.standalone);
  els.btnOpenLocal.classList.toggle("hidden", !showOpenLocal);

  els.searchBox.classList.toggle("hidden", state.activeMode === "native");
}

function uint8ToBase64(u8) {
  const CHUNK = 0x8000;
  let bin = "";
  for (let i = 0; i < u8.length; i += CHUNK) {
    bin += String.fromCharCode(...u8.subarray(i, i + CHUNK));
  }
  return btoa(bin);
}

async function openDocumentSmart(fileMeta, opts = {}) {
  const mySeq = ++renderSeq;
  const format = fileMeta.format || inferFormatFromName(fileMeta.name);
  const focus = opts.focus || {};
  state.lastFocus = focus;

  const wantNative =
    opts.wantMode === "native"
      ? !bridge.standalone && format !== "csv"
      : opts.wantMode === "web"
        ? false
        : shouldPreferNative(format);

  if (wantNative) {
    cleanupActiveViewer();
    state.currentFile = fileMeta;
    els.fileBadge.style.display = "inline-flex";
    els.extPill.className = `ext-pill ext-${format}`;
    els.extPill.textContent = format.toUpperCase();
    els.fileTitle.textContent = fileMeta.name;
    els.fileTitle.title = fileMeta.path || fileMeta.name;
    state.activeMode = "native";
    state.activeEngine = "";
    updateModeControls(format);
    showStageMessage(`Rendering native layout for ${fileMeta.name}…`);

    try {
      const cacheKey = fileMeta.path || fileMeta.uri || fileMeta.name;
      const fallbackBytes =
        opts.predecodedBytes ||
        (state.cachedWebBytesKey === cacheKey ? state.cachedWebBytes : null);
      let b64 = opts.inlineBase64 || null;
      if (!fileMeta.path && !b64 && fallbackBytes) {
        b64 = uint8ToBase64(fallbackBytes);
      }
      const prepRes = await bridge.callServerTool("app_prepare_native_view", {
        ...(fileMeta.path ? { path: fileMeta.path } : {}),
        name: fileMeta.name,
        ...(!fileMeta.path && b64 ? { base64: b64 } : {}),
        forceRefresh: Boolean(opts.forceRefresh)
      });
      if (mySeq !== renderSeq) return;

      const sc = prepRes?.structuredContent;
      if (sc?.supported) {
        cleanupActiveViewer();
        state.currentFile = fileMeta;
        state.activeMode = "native";
        state.activeEngine = sc.engine || "";
        const viewer = renderNativePagesView(sc, fileMeta, els.stage, bridge, {
          initialPage: opts.preservePage || 1,
          barHostEl: els.appShell,
          onAnnotationCountChange: (count) => {
            els.annotateBadge.textContent = String(count);
            els.annotateBadge.classList.toggle("hidden", count === 0);
          },
          onAnnotateModeChange: (on) => {
            els.btnAnnotate.classList.toggle("active", on);
          },
          onOutlineUpdated: (items) => {
            state.outline = items;
            renderDrawer();
          },
          onToast: showToast
        });
        state.activeViewer = viewer;
        state.outline = viewer.outline || [];
        updateModeControls(format);
        applyVisualPrefs(false);
        renderDrawer();
        startLiveWatcher();
        bridge.reportSize();
        return;
      }

      if (opts.wantMode === "native") {
        showToast(sc?.reason || "Native layout unavailable — switching to Web view");
      }
    } catch (err) {
      if (mySeq !== renderSeq) return;
      if (opts.wantMode === "native") {
        showToast(err?.message || "Native layout failed — switching to Web view");
      }
    }
  }

  // Web mode rendering
  let bytes = opts.predecodedBytes || null;
  const cacheKey = fileMeta.path || fileMeta.uri || fileMeta.name;
  if (!bytes && !opts.forceRefresh && state.cachedWebBytes && state.cachedWebBytesKey === cacheKey) {
    bytes = state.cachedWebBytes;
  }
  if (!bytes && opts.inlineBase64) {
    bytes = base64ToUint8Array(opts.inlineBase64);
  }
  if (!bytes && fileMeta.path) {
    showStreamProgress(fileMeta.name, 0, fileMeta.size || 0);
    bytes = await fetchFullBytesFromServer(fileMeta.path, null, (loaded, total) => {
      if (mySeq === renderSeq) showStreamProgress(fileMeta.name, loaded, total);
    });
  }
  if (!bytes && fileMeta.uri?.startsWith("antigravity-file://")) {
    const res = await bridge.readHostResource(fileMeta.uri);
    const item = Array.isArray(res?.contents) ? res.contents[0] : res;
    if (typeof item?.blob === "string" && item.blob.length > 0) {
      bytes = base64ToUint8Array(item.blob);
    } else if (typeof item?.text === "string") {
      bytes = new TextEncoder().encode(item.text);
    }
  }
  if (mySeq !== renderSeq) return;
  if (!bytes) {
    throw new Error("Unable to load document bytes.");
  }

  state.cachedWebBytes = bytes;
  state.cachedWebBytesKey = cacheKey;
  await renderDocumentBytes(bytes, fileMeta, focus);
}

async function renderDocumentBytes(bytes, fileMeta, focus = {}) {
  cleanupActiveViewer();

  state.currentFile = fileMeta;
  state.activeMode = "web";
  state.activeEngine = "";
  state.cachedWebBytes = bytes;
  state.cachedWebBytesKey = fileMeta.path || fileMeta.uri || fileMeta.name;

  els.fileBadge.style.display = "inline-flex";
  els.extPill.className = `ext-pill ext-${fileMeta.format}`;
  els.extPill.textContent = fileMeta.format.toUpperCase();
  els.fileTitle.textContent = fileMeta.name;
  els.fileTitle.title = fileMeta.path || fileMeta.name;
  updateModeControls(fileMeta.format);

  const fmt = fileMeta.format;
  let viewer;
  if (fmt === "docx") {
    viewer = await renderDocx(bytes, els.stage, {
      onOpenLink: (href) => bridge.openLink(href)
    });
  } else if (fmt === "xlsx" || fmt === "csv") {
    const uriToWrite = fileMeta.uri;
    viewer = await renderSpreadsheet(bytes, fmt, fileMeta.name, els.stage, {
      initialSheet: focus.sheet,
      canWrite: Boolean(
        fmt === "csv" &&
        uriToWrite?.startsWith("antigravity-file://") &&
        bridge.canWriteHostResource()
      ),
      onSaveCsv: async (csvText) => {
        const writeRes = await bridge.writeHostResource(uriToWrite, { text: csvText });
        if (writeRes?.isError) {
          throw new Error(writeRes.error || "Failed to save file.");
        }
        showToast(`Saved ${fileMeta.name}`);
      },
      onSearchCount: (hits) => {
        els.searchCount.textContent = hits === null ? "" : String(hits);
      },
      onSelectionChange: (sel) => setSelectionPayload(sel)
    });
  } else if (fmt === "pptx") {
    viewer = await renderPptx(bytes, els.stage, {
      initialSlide: focus.slide,
      onRender: () => {
        if (els.searchInput.value.trim()) applyActiveSearch();
      }
    });
  } else if (fmt === "pdf") {
    viewer = await renderPdf(bytes, fileMeta, els.stage, bridge);
  } else {
    throw new Error(`Unsupported format: ${fmt}`);
  }

  state.activeViewer = viewer;
  state.outline = viewer.outline || [];
  applyVisualPrefs(false);
  if (els.searchInput.value.trim()) {
    applyActiveSearch();
  } else {
    els.searchCount.textContent = "";
  }
  renderDrawer();
  startLiveWatcher();
  bridge.reportSize();
}

async function invokeOpenInLocalApp(absPath) {
  const res = await bridge.callServerTool("app_open_in_native_app", { path: absPath });
  if (res?.isError) {
    throw new Error(res.content?.[0]?.text || "调用本机 Office 打开失败");
  }
  return res?.structuredContent || {};
}

async function openRemotePath(filePath, focus = {}) {
  if (bridge.standalone) return;
  try {
    if (state.linkClickAction === "local_app") {
      await invokeOpenInLocalApp(filePath);
      showToast(`已用本机应用打开：${filePath}`);
      return;
    }
    showStageMessage(`Loading ${filePath}…`);
    const res = await bridge.callServerTool("preview_office_file", {
      path: filePath,
      ...(focus.sheet ? { sheet: focus.sheet } : {}),
      ...(focus.slide ? { slide: focus.slide } : {})
    });
    if (res?.isError) {
      throw new Error(res.content?.[0]?.text || "Failed to open file");
    }
    if (res?.structuredContent) {
      await handleStructuredResult(res.structuredContent);
    }
  } catch (err) {
    cleanupActiveViewer();
    state.currentFile = null;
    updateModeControls("csv");
    showStageMessage(`Failed to open file: ${err.message || err}`, true);
    showToast(err.message || "Failed to open file");
  }
}

async function handleLocalDroppedFile(file) {
  const ext = (file.name.split(".").pop() || "").toLowerCase();
  if (ext === "xls") {
    showToast("Legacy .xls binary format is not supported. Save as .xlsx or .csv.");
    return;
  }
  const map = {
    docx: "docx",
    xlsx: "xlsx",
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
  els.toolbar?.classList.remove("hidden");
  els.fileBadge.style.display = "none";
  const home = document.createElement("div");
  home.className = "home-screen";

  home.innerHTML = `
    <h2 style="margin:0 0 6px;font-size:17px;">Office &amp; Document Preview</h2>
    <p style="margin:0 0 14px;color:var(--text-secondary);">
      100% offline sandboxed viewer for <strong>.docx</strong>, <strong>.xlsx</strong>, <strong>.csv</strong>, <strong>.pptx</strong>, and <strong>.pdf</strong>.
    </p>
    <div class="link-mode-card">
      <div class="link-mode-title">点击对话中蓝色文件链接时的默认行为</div>
      <div class="link-mode-options">
        <button id="opt-mode-preview" class="link-mode-opt${state.linkClickAction === "preview" ? " active" : ""}">
          <span class="opt-name">侧栏无锁预览（默认）</span>
          <span class="opt-desc">原版排版快览、不锁原文件、支持画框批注</span>
        </button>
        <button id="opt-mode-local" class="link-mode-opt${state.linkClickAction === "local_app" ? " active" : ""}">
          <span class="opt-name">直接用本机 Office 打开</span>
          <span class="opt-desc">点蓝字立刻呼出本地 Word / Excel / PPT</span>
        </button>
      </div>
    </div>
    <div class="path-bar">
      <input id="home-path-input" class="path-input" placeholder="Paste local file path (e.g. D:\\report.docx or ~/metrics.xlsx)…" />
      <button id="home-open-btn" class="btn btn-primary">Open File</button>
    </div>
    <div id="home-drop-zone" class="drop-zone">
      <div style="font-weight:600;margin-bottom:4px;">Drop any Office or PDF file here, or click to browse</div>
      <div style="font-size:11.5px;color:var(--text-secondary);">Zero cloud upload — parsed locally inside isolated iframe</div>
      <input id="home-file-picker" type="file" accept=".docx,.xlsx,.csv,.tsv,.pptx,.pdf" style="display:none;" />
    </div>
    <div id="home-quick-list"></div>
  `;

  els.stage.innerHTML = "";
  els.stage.appendChild(home);

  const btnOptPreview = home.querySelector("#opt-mode-preview");
  const btnOptLocal = home.querySelector("#opt-mode-local");
  async function selectLinkClickAction(nextAction) {
    const prevAction = state.linkClickAction;
    state.linkClickAction = nextAction;
    btnOptPreview.classList.toggle("active", nextAction === "preview");
    btnOptLocal.classList.toggle("active", nextAction === "local_app");
    if (!bridge.standalone) {
      try {
        const res = await bridge.callServerTool("app_update_preferences", {
          linkClickAction: nextAction
        });
        if (res?.isError) {
          throw new Error(res.content?.[0]?.text || "保存偏好设置失败");
        }
      } catch (err) {
        state.linkClickAction = prevAction;
        btnOptPreview.classList.toggle("active", prevAction === "preview");
        btnOptLocal.classList.toggle("active", prevAction === "local_app");
        showToast(err?.message || "保存偏好设置失败，请重试");
        return;
      }
    }
    showToast(
      nextAction === "local_app"
        ? "已切换：点蓝字直接用本机 Office 打开"
        : "已切换：点蓝字在侧栏无锁预览"
    );
  }
  btnOptPreview.onclick = () => selectLinkClickAction("preview");
  btnOptLocal.onclick = () => selectLinkClickAction("local_app");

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
  dropZone.addEventListener("dragenter", () => dropZone.classList.add("dragover"));
  dropZone.addEventListener("dragleave", () => dropZone.classList.remove("dragover"));
  dropZone.addEventListener("drop", () => dropZone.classList.remove("dragover"));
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

      const pill = document.createElement("span");
      pill.className = `ext-pill ext-${item.format || "docx"}`;
      pill.style.fontSize = "9px";
      pill.style.padding = "1px 5px";
      pill.style.borderRadius = "3px";
      pill.textContent = (item.format || "doc").toUpperCase();

      const nameEl = document.createElement("span");
      nameEl.className = "name";
      nameEl.textContent = item.name;

      const sizeEl = document.createElement("span");
      sizeEl.style.color = "var(--text-tertiary)";
      sizeEl.style.fontSize = "11px";
      sizeEl.textContent = `${((item.size || 0) / 1024).toFixed(1)} KB`;

      row.appendChild(pill);
      row.appendChild(nameEl);
      row.appendChild(sizeEl);
      row.onclick = () => openRemotePath(item.path);
      quickList.appendChild(row);
    }
  }
  bridge.reportSize();
}

function inferFormatFromName(fileName = "") {
  const ext = (String(fileName).split(".").pop() || "").toLowerCase();
  const map = {
    docx: "docx",
    xlsx: "xlsx",
    csv: "csv",
    tsv: "csv",
    pptx: "pptx",
    pdf: "pdf"
  };
  return map[ext] || "docx";
}

async function streamAndRenderMatch(match, resourceUri = "", opts = {}) {
  const fileMeta = {
    path: match.path,
    uri: match.uri,
    name: match.name,
    format: match.format || inferFormatFromName(match.name),
    size: match.size || 0,
    mtimeMs: match.mtimeMs || Date.now()
  };
  await openDocumentSmart(fileMeta, opts);
  if (resourceUri) state.loadedResourceUri = resourceUri;
}

function renderFallbackCard(fileName, reasonText, matches = [], resourceUri = "") {
  const card = document.createElement("div");
  card.className = "fallback-card";

  const title = document.createElement("h3");
  title.style.margin = "0 0 8px";
  title.textContent = `Large or Restricted File: ${fileName}`;
  card.appendChild(title);

  const reason = document.createElement("div");
  reason.className = "fallback-reason";
  reason.textContent = reasonText;
  card.appendChild(reason);

  if (matches.length > 0) {
    const pickLabel = document.createElement("div");
    pickLabel.style.fontWeight = "600";
    pickLabel.style.marginBottom = "8px";
    pickLabel.textContent = "Multiple matching local files found — click one to open:";
    card.appendChild(pickLabel);

    const list = document.createElement("div");
    list.className = "match-list";
    for (const m of matches) {
      const btn = document.createElement("button");
      btn.className = "match-item";

      const left = document.createElement("div");
      left.style.minWidth = "0";
      left.style.flex = "1";
      const nm = document.createElement("div");
      nm.style.fontWeight = "600";
      nm.textContent = m.name;
      const pth = document.createElement("div");
      pth.className = "match-path";
      pth.textContent = m.path;
      pth.title = m.path;
      left.appendChild(nm);
      left.appendChild(pth);

      const sz = document.createElement("span");
      sz.style.fontSize = "11.5px";
      sz.style.color = "var(--text-secondary)";
      sz.style.whiteSpace = "nowrap";
      sz.textContent = `${((m.size || 0) / (1024 * 1024)).toFixed(2)} MB`;

      btn.appendChild(left);
      btn.appendChild(sz);
      btn.onclick = async () => {
        try {
          state.failedResourceUri = "";
          await streamAndRenderMatch(m, resourceUri);
        } catch (err) {
          renderFallbackCard(fileName, err.message || String(err), matches, resourceUri);
        }
      };
      list.appendChild(btn);
    }
    card.appendChild(list);
  }

  const tip = document.createElement("p");
  tip.style.margin = "0 0 10px";
  tip.style.color = "var(--text-secondary)";
  tip.textContent =
    "Antigravity's built-in file bridge limits direct reads to 10 MB. Paste the local file path or drop the file below to stream any size locally:";
  card.appendChild(tip);

  const pathBar = document.createElement("div");
  pathBar.className = "path-bar";
  const pathInput = document.createElement("input");
  pathInput.className = "path-input";
  pathInput.placeholder = `Paste full path to ${fileName} (e.g. E:\\docs\\${fileName})…`;
  const openBtn = document.createElement("button");
  openBtn.className = "btn btn-primary";
  openBtn.textContent = "Open File";
  openBtn.onclick = () => {
    const v = pathInput.value.trim();
    if (v) {
      state.failedResourceUri = "";
      openRemotePath(v);
    }
  };
  pathInput.addEventListener("keydown", (e) => {
    if (e.key === "Enter" && pathInput.value.trim()) {
      state.failedResourceUri = "";
      openRemotePath(pathInput.value.trim());
    }
  });
  pathBar.appendChild(pathInput);
  pathBar.appendChild(openBtn);
  card.appendChild(pathBar);

  const dropZone = document.createElement("div");
  dropZone.className = "drop-zone";
  dropZone.style.marginBottom = "0";
  const dTitle = document.createElement("div");
  dTitle.style.fontWeight = "600";
  dTitle.textContent = "Drop file here, or click to browse";
  const picker = document.createElement("input");
  picker.type = "file";
  picker.accept = ".docx,.xlsx,.csv,.tsv,.pptx,.pdf";
  picker.style.display = "none";
  dropZone.onclick = () => picker.click();
  dropZone.addEventListener("dragenter", () => dropZone.classList.add("dragover"));
  dropZone.addEventListener("dragleave", () => dropZone.classList.remove("dragover"));
  dropZone.addEventListener("drop", () => dropZone.classList.remove("dragover"));
  picker.onchange = () => {
    if (picker.files?.[0]) handleLocalDroppedFile(picker.files[0]);
  };
  dropZone.appendChild(dTitle);
  dropZone.appendChild(picker);
  card.appendChild(dropZone);

  els.stage.innerHTML = "";
  els.stage.appendChild(card);
  bridge.reportSize();
}

function renderLocalOpenedCard(match) {
  cleanupActiveViewer();
  state.currentFile = null;
  els.toolbar?.classList.add("hidden");
  els.sideDrawer?.classList.add("hidden");

  const card = document.createElement("div");
  card.className = "fallback-card local-opened-card";
  card.style.marginTop = "48px";
  card.style.textAlign = "center";

  const h3 = document.createElement("h3");
  h3.style.margin = "0 0 8px";
  h3.textContent = `已直接用本机应用打开：${match.name}`;
  card.appendChild(h3);

  const pathEl = document.createElement("div");
  pathEl.className = "match-path";
  pathEl.style.marginBottom = "12px";
  pathEl.textContent = match.path;
  pathEl.title = match.path;
  card.appendChild(pathEl);

  const note = document.createElement("div");
  note.style.fontSize = "12px";
  note.style.color = "var(--text-secondary)";
  note.style.lineHeight = "1.6";
  note.textContent =
    "Antigravity 客户端在点击蓝字链接时会固定打开右侧标签页，本插件已为您自动直接唤起本机 Office。可直接关闭此标签页；如需改回侧栏预览，请在左侧插件栏调整。";
  card.appendChild(note);

  els.stage.innerHTML = "";
  els.stage.appendChild(card);
  bridge.reportSize();
}

function renderLocalLaunchPicker(fileName, matches, fileObj, resourceUri) {
  const card = document.createElement("div");
  card.className = "fallback-card local-opened-card";

  const title = document.createElement("h3");
  title.style.margin = "0 0 8px";
  title.textContent = `准备用本机应用打开：${fileName}`;
  card.appendChild(title);

  if (matches.length > 0) {
    const label = document.createElement("div");
    label.style.marginBottom = "8px";
    label.style.color = "var(--text-secondary)";
    label.textContent = "找到多个同名文件，点击一个用本机 Office 打开：";
    card.appendChild(label);

    const list = document.createElement("div");
    list.className = "match-list";
    for (const m of matches) {
      const btn = document.createElement("button");
      btn.className = "match-item";
      const nm = document.createElement("div");
      nm.style.fontWeight = "600";
      nm.textContent = m.name;
      const pt = document.createElement("div");
      pt.className = "match-path";
      pt.textContent = m.path;
      const left = document.createElement("div");
      left.style.minWidth = "0";
      left.appendChild(nm);
      left.appendChild(pt);
      btn.appendChild(left);
      btn.onclick = async () => {
        try {
          await invokeOpenInLocalApp(m.path);
          state.handledLocalLaunchUri = resourceUri;
          renderLocalOpenedCard(m);
        } catch (err) {
          showToast(err.message || "打开失败");
        }
      };
      list.appendChild(btn);
    }
    card.appendChild(list);
  } else {
    const tip = document.createElement("p");
    tip.style.margin = "0 0 10px";
    tip.style.color = "var(--text-secondary)";
    tip.textContent = `未在浅层目录找到 ${fileName}，请粘贴一次完整路径（之后会自动记住所在文件夹）：`;
    card.appendChild(tip);

    const bar = document.createElement("div");
    bar.className = "path-bar";
    const input = document.createElement("input");
    input.className = "path-input";
    input.placeholder = `例如 E:\\docs\\${fileName}`;
    const goBtn = document.createElement("button");
    goBtn.className = "btn btn-primary";
    goBtn.textContent = "用本机打开";
    goBtn.onclick = async () => {
      const v = input.value.trim();
      if (!v) return;
      try {
        const sc = await invokeOpenInLocalApp(v);
        renderLocalOpenedCard({ path: sc?.path || v, name: sc?.name || fileName });
      } catch (err) {
        showToast(err.message || "路径无效或无法打开");
      }
    };
    bar.appendChild(input);
    bar.appendChild(goBtn);
    card.appendChild(bar);
  }

  const fallbackBtn = document.createElement("button");
  fallbackBtn.className = "btn";
  fallbackBtn.style.marginTop = "10px";
  fallbackBtn.textContent = "改为在侧栏无锁预览";
  fallbackBtn.onclick = () => openAntigravityFileResource(fileObj, { forcePreview: true });
  card.appendChild(fallbackBtn);

  els.stage.innerHTML = "";
  els.stage.appendChild(card);
  bridge.reportSize();
}

async function openAntigravityFileResource(fileObj, opts = {}) {
  const resourceUri = fileObj?.resourceUri || "";
  const fileName = fileObj?.name || "Document";
  const forcePreview = Boolean(opts.forcePreview);
  if (!resourceUri) return;

  if (!forcePreview && state.linkClickAction === "local_app" && !bridge.standalone) {
    if (
      state.handledLocalLaunchUri === resourceUri ||
      state.loadingResourceUri === resourceUri
    ) {
      return;
    }
    state.lastFileObj = fileObj;
    state.loadingResourceUri = resourceUri;
    state.isFileViewerMode = true;
    try {
      showStageMessage(`正在用本机 Office 打开 ${fileName}…`);
      let matches = Array.isArray(opts.localMatches) ? opts.localMatches : null;
      if (!matches) {
        const locRes = await bridge.callServerTool("app_locate_file_by_name", { name: fileName });
        matches = Array.isArray(locRes?.structuredContent?.matches)
          ? locRes.structuredContent.matches
          : [];
      }
      const largeMatches = matches.filter((m) => (m.size || 0) > 10 * 1024 * 1024);
      const exactMatch =
        matches.length === 1 ? matches[0] : largeMatches.length === 1 ? largeMatches[0] : null;
      if (exactMatch) {
        await invokeOpenInLocalApp(exactMatch.path);
        state.handledLocalLaunchUri = resourceUri;
        renderLocalOpenedCard(exactMatch);
      } else {
        els.toolbar?.classList.remove("hidden");
        renderLocalLaunchPicker(fileName, matches, fileObj, resourceUri);
      }
    } catch (err) {
      showToast(err.message || "调用本机 Office 失败，改为侧栏预览");
      state.loadingResourceUri = "";
      await openAntigravityFileResource(fileObj, { forcePreview: true });
      return;
    } finally {
      state.loadingResourceUri = "";
    }
    return;
  }

  els.toolbar?.classList.remove("hidden");

  if (
    state.loadedResourceUri === resourceUri ||
    state.loadingResourceUri === resourceUri ||
    state.failedResourceUri === resourceUri
  ) {
    return;
  }
  state.lastFileObj = fileObj;
  state.loadingResourceUri = resourceUri;
  state.isFileViewerMode = true;
  state.drawerTab = "outline";

  const format =
    fileObj.format && fileObj.format !== "unknown"
      ? fileObj.format
      : inferFormatFromName(fileName);

  // Fast path for Native mode: locate local file directly without pulling >10MB bytes through host bridge
  if (shouldPreferNative(format) && !bridge.standalone) {
    try {
      showStageMessage(`Locating ${fileName} for native layout…`);
      const locRes = await bridge.callServerTool("app_locate_file_by_name", { name: fileName });
      const matches = Array.isArray(locRes?.structuredContent?.matches)
        ? locRes.structuredContent.matches
        : [];
      const largeMatches = matches.filter((m) => (m.size || 0) > 10 * 1024 * 1024);
      if (matches.length === 1) {
        state.failedResourceUri = "";
        await streamAndRenderMatch(matches[0], resourceUri);
        state.loadingResourceUri = "";
        return;
      }
      if (largeMatches.length === 1) {
        state.failedResourceUri = "";
        await streamAndRenderMatch(largeMatches[0], resourceUri);
        state.loadingResourceUri = "";
        return;
      }
    } catch {
      // Fall back to host resource read
    }
  }

  showStageMessage(`Rendering ${fileName}…`);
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

    state.loadedResourceUri = resourceUri;
    state.failedResourceUri = "";
    await openDocumentSmart(
      {
        path: "",
        uri: resourceUri,
        name: fileName,
        format,
        size: bytes.byteLength,
        mtimeMs: Date.now()
      },
      {
        inlineBase64: typeof item.blob === "string" ? item.blob : null,
        predecodedBytes: bytes
      }
    );
  } catch (hostErr) {
    try {
      showStageMessage(`Host limit exceeded — locating "${fileName}" locally…`);
      const locRes = await bridge.callServerTool("app_locate_file_by_name", { name: fileName });
      const matches = Array.isArray(locRes?.structuredContent?.matches)
        ? locRes.structuredContent.matches
        : [];
      const largeMatches = matches.filter((m) => (m.size || 0) > 10 * 1024 * 1024);

      if (matches.length === 1) {
        await streamAndRenderMatch(matches[0], resourceUri);
        return;
      }
      if (largeMatches.length === 1) {
        await streamAndRenderMatch(largeMatches[0], resourceUri);
        return;
      }

      state.loadedResourceUri = "";
      state.failedResourceUri = resourceUri;
      renderFallbackCard(
        fileName,
        hostErr?.message || String(hostErr),
        matches,
        resourceUri
      );
    } catch (fallbackErr) {
      state.loadedResourceUri = "";
      state.failedResourceUri = resourceUri;
      renderFallbackCard(
        fileName,
        `${hostErr?.message || hostErr}\n${fallbackErr?.message || fallbackErr}`,
        [],
        resourceUri
      );
    }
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
    if (
      sc.preferences.viewMode === "auto" ||
      sc.preferences.viewMode === "native" ||
      sc.preferences.viewMode === "web"
    ) {
      state.viewMode = sc.preferences.viewMode;
    }
    if (
      sc.preferences.linkClickAction === "preview" ||
      sc.preferences.linkClickAction === "local_app"
    ) {
      state.linkClickAction = sc.preferences.linkClickAction;
    }
  }

  if (sc.mode === "antigravity_file" && sc.file?.resourceUri) {
    clearTimeout(state.pendingFileTimer);
    state.pendingFileTimer = null;
    state.pendingFileObj = null;
    if (sc.launchedLocally && sc.localFile) {
      state.handledLocalLaunchUri = sc.file.resourceUri;
      renderLocalOpenedCard(sc.localFile);
      return;
    }
    await openAntigravityFileResource(sc.file, { localMatches: sc.localMatches });
    return;
  }

  els.toolbar?.classList.remove("hidden");

  state.isFileViewerMode = false;
  if (sc.mode === "document" && sc.file) {
    await openDocumentSmart(sc.file, {
      inlineBase64: sc.file.inlineBase64,
      focus: sc.focus || {}
    });
  } else {
    cleanupActiveViewer();
    state.currentFile = null;
    state.cachedWebBytes = null;
    state.cachedWebBytesKey = "";
    state.outline = [];
    state.activeEngine = "";
    updateModeControls("csv");
    state.drawerTab = "files";
    state.drawerOpen = state.workspaceFiles.length > 0 && !bridge.isInlineSurface();
    renderDrawer();
    renderBrowserHome();
  }
}

function startLiveWatcher() {
  clearInterval(state.watchTimer);
  if (!state.currentFile?.path || bridge.standalone) return;

  state.watchTimer = setInterval(async () => {
    if (document.hidden) return;
    try {
      const res = await bridge.callServerTool("app_stat_file", {
        path: state.currentFile.path
      });
      const st = res?.structuredContent;
      if (st?.exists && st.mtimeMs && st.mtimeMs > state.currentFile.mtimeMs) {
        const ann = state.activeViewer?.getAnnotator?.();
        if (ann?.hasUnsent?.()) {
          state.currentFile.mtimeMs = st.mtimeMs;
          showToast("文档已更新 — 发送批注后点击右上角 ↻ 可查看最新版");
          return;
        }
        const prevPage = state.activeViewer?.getCurrentPage?.() || 1;
        const keepMode = state.activeMode;
        await openDocumentSmart(
          {
            ...state.currentFile,
            size: st.size,
            mtimeMs: st.mtimeMs
          },
          {
            wantMode: keepMode,
            forceRefresh: true,
            preservePage: prevPage,
            focus: state.lastFocus
          }
        );
        showToast(
          keepMode === "native"
            ? "Auto-reloaded native layout"
            : "Auto-reloaded latest edits"
        );
      }
    } catch {
      // Ignore transient stat error
    }
  }, 2800);
}

window.addEventListener("dragover", (e) => e.preventDefault());
window.addEventListener("drop", (e) => {
  e.preventDefault();
  if (e.dataTransfer?.files?.[0]) {
    handleLocalDroppedFile(e.dataTransfer.files[0]);
  }
});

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
  applyVisualPrefs(false);
  if (!bridge.standalone) {
    bridge.callServerTool("app_update_preferences", { paperMode: state.paperMode }).catch(() => {});
  }
};
els.btnZoomOut.onclick = () => {
  state.zoom = Math.max(60, state.zoom - 10);
  applyVisualPrefs(true);
};
els.btnZoomIn.onclick = () => {
  state.zoom = Math.min(180, state.zoom + 10);
  applyVisualPrefs(true);
};
els.btnZoomReset.onclick = () => {
  state.zoom = 100;
  applyVisualPrefs(true);
};
els.btnModeNative.onclick = () => {
  if (!state.currentFile || state.activeMode === "native") return;
  openDocumentSmart(state.currentFile, {
    wantMode: "native",
    focus: state.lastFocus
  }).catch((err) => showToast(err.message || "Failed to switch to Native mode"));
};

els.btnModeWeb.onclick = () => {
  if (!state.currentFile || state.activeMode === "web") return;
  openDocumentSmart(state.currentFile, {
    wantMode: "web",
    focus: state.lastFocus
  }).catch((err) => showToast(err.message || "Failed to switch to Web mode"));
};

els.btnAnnotate.onclick = () => {
  const next = state.activeViewer?.toggleAnnotateMode?.();
  if (typeof next === "boolean") {
    els.btnAnnotate.classList.toggle("active", next);
    if (next) showToast("已进入框选批注模式：在页面拖拽画红框，或按 Esc 退出");
  }
};

els.btnOpenLocal.onclick = async () => {
  if (!state.currentFile?.path || bridge.standalone) return;
  try {
    await invokeOpenInLocalApp(state.currentFile.path);
    showToast(`已拉起本机应用打开 ${state.currentFile.name}`);
  } catch (err) {
    showToast(err.message || "打开本机应用失败");
  }
};

els.btnRefresh.onclick = () => {
  state.failedResourceUri = "";
  if (state.activeViewer?.isDirty?.()) {
    showToast("Save or discard CSV edits before reloading");
    return;
  }
  const prevPage = state.activeViewer?.getCurrentPage?.() || 1;
  if (state.currentFile?.path) {
    const keepUri = state.loadedResourceUri;
    streamAndRenderMatch(state.currentFile, keepUri, {
      wantMode: state.activeMode,
      forceRefresh: true,
      preservePage: prevPage,
      focus: state.lastFocus
    }).catch((err) => {
      showStageMessage(`Failed to reload: ${err.message || err}`, true);
    });
  } else if (state.loadedResourceUri && state.currentFile) {
    const prevUri = state.loadedResourceUri;
    state.loadedResourceUri = "";
    openAntigravityFileResource({
      name: state.currentFile.name,
      resourceUri: prevUri,
      format: state.currentFile.format
    });
  } else if (state.lastFileObj) {
    openAntigravityFileResource(state.lastFileObj);
  }
};

els.searchInput.addEventListener("input", applyActiveSearch);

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

bridge.ontoolinput = ({ arguments: args }) => {
  if (args?.file?.resourceUri) {
    state.pendingFileObj = args.file;
    showStageMessage(`正在准备打开 ${args.file.name || "文档"}…`);
    clearTimeout(state.pendingFileTimer);
    state.pendingFileTimer = setTimeout(async () => {
      const pending = state.pendingFileObj;
      state.pendingFileObj = null;
      if (!pending) return;
      if (!bridge.standalone) {
        try {
          const prefRes = await bridge.callServerTool("app_update_preferences", {});
          const act = prefRes?.structuredContent?.preferences?.linkClickAction;
          if (act === "preview" || act === "local_app") state.linkClickAction = act;
        } catch {
          // Use cached preference
        }
      }
      openAntigravityFileResource(pending);
    }, 600);
    return;
  }
  if (args?.path) {
    showStageMessage(`Opening ${args.path}…`);
  }
};

bridge.ontoolresult = (result) => {
  if (result?.structuredContent) {
    handleStructuredResult(result.structuredContent).catch((err) => {
      showStageMessage(`Failed to render document: ${err.message}`, true);
    });
  }
};

(async () => {
  renderBrowserHome();
  await bridge.connect();
  applyVisualPrefs(false);
})();
