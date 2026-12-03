/**
 * Print-Accurate Native Layout Paginated Viewer
 * Supports two-phase progressive page loading (Pages 1-4 fast path -> full PDF),
 * dynamic Portrait/Landscape aspect ratio updates, and embedded box-selection annotation.
 */

import { base64ToUint8Array } from "../zip.js";
import { createPageAnnotator } from "../annotator.js";

const ENGINE_LABELS = {
  "ms-office": "Microsoft Office",
  libreoffice: "LibreOffice",
  "native-pdf": "Native PDF"
};

export function renderNativePagesView(meta, fileMeta, stageEl, bridge, options = {}) {
  let disposed = false;
  let stageState = meta.stage || "ready";
  let fullPdfUri = meta.pdfUri || "";
  const blobUrls = [];
  const loadedPages = new Set();
  const inFlightPages = new Set();
  const pendingQueue = [];
  let activeWorkers = 0;
  let currentPage = 1;
  let pollTimer = null;

  let pageEntries =
    Array.isArray(meta.pages) && meta.pages.length > 0
      ? meta.pages
      : Array.from({ length: meta.pageCount || 1 }, (_, i) => ({
          page: i + 1,
          width: 794,
          height: 1123
        }));

  const deck = document.createElement("div");
  deck.className = "native-deck";

  const sheetByPage = new Map();
  const outlineItems = [];

  function mountPageImage(pageNum, b64) {
    if (disposed || !b64) return;
    const sheet = sheetByPage.get(pageNum);
    if (!sheet || loadedPages.has(pageNum)) return;

    const bytes = base64ToUint8Array(b64);
    const url = URL.createObjectURL(new Blob([bytes], { type: "image/png" }));
    blobUrls.push(url);

    const img = document.createElement("img");
    img.className = "native-page-img";
    img.draggable = false;
    img.alt = `${fileMeta?.name || "Document"} — Page ${pageNum}`;
    img.src = url;

    const skel = sheet.querySelector(".native-page-skeleton");
    if (skel) skel.remove();
    sheet.insertBefore(img, sheet.firstChild);
    loadedPages.add(pageNum);
  }

  function createSheetForPage(pg, totalPages) {
    const isLandscape = pg.width > pg.height;
    const sheet = document.createElement("section");
    sheet.className = `native-page-sheet ${
      isLandscape ? "native-page-landscape" : "native-page-portrait"
    }`;
    sheet.id = `native-page-${pg.page}`;
    sheet.dataset.page = String(pg.page);
    sheet.style.aspectRatio = `${pg.width} / ${pg.height}`;

    const skel = document.createElement("div");
    skel.className = "native-page-skeleton";
    skel.textContent = `Rendering page ${pg.page}…`;
    sheet.appendChild(skel);

    const badge = document.createElement("span");
    badge.className = "native-page-num";
    badge.textContent = isLandscape
      ? `Page ${pg.page} / ${totalPages} • Landscape`
      : `Page ${pg.page} / ${totalPages}`;
    sheet.appendChild(badge);

    sheetByPage.set(pg.page, sheet);
    outlineItems[pg.page - 1] = {
      id: `native-page-${pg.page}`,
      level: 1,
      text: isLandscape ? `Page ${pg.page} (Landscape)` : `Page ${pg.page}`,
      onSelect: () => scrollToPage(pg.page)
    };
    return sheet;
  }

  for (const pg of pageEntries) {
    deck.appendChild(createSheetForPage(pg, pageEntries.length));
  }

  if (meta.initialPages && typeof meta.initialPages === "object") {
    for (const [pStr, b64] of Object.entries(meta.initialPages)) {
      mountPageImage(Number(pStr), b64);
    }
  }

  // Floating navigation & status bar
  const nav = document.createElement("div");
  nav.className = "native-nav-bar";

  const enginePill = document.createElement("span");
  enginePill.className = "engine-badge";
  enginePill.textContent = ENGINE_LABELS[meta.engine] || meta.engine || "Native";
  nav.appendChild(enginePill);

  const partialPill = document.createElement("span");
  partialPill.className = `native-partial-pill${stageState === "partial" ? "" : " hidden"}`;
  partialPill.textContent = `前 ${meta.readyPages || 4} 页已就绪，其余页后台生成中…`;
  nav.appendChild(partialPill);

  const prevBtn = document.createElement("button");
  prevBtn.className = "btn";
  prevBtn.textContent = "↑";
  prevBtn.title = "Previous page";
  prevBtn.onclick = () => scrollToPage(Math.max(1, currentPage - 1));
  nav.appendChild(prevBtn);

  const pageInput = document.createElement("input");
  pageInput.type = "number";
  pageInput.min = "1";
  pageInput.max = String(pageEntries.length);
  pageInput.value = "1";
  pageInput.className = "native-page-input";
  pageInput.title = "Jump to page";
  pageInput.addEventListener("keydown", (ev) => {
    if (ev.key === "Enter") {
      const target = Math.max(1, Math.min(pageEntries.length, Number(pageInput.value) || 1));
      scrollToPage(target);
    }
  });
  nav.appendChild(pageInput);

  const totalSpan = document.createElement("span");
  totalSpan.style.fontSize = "12px";
  totalSpan.style.color = "var(--text-secondary)";
  totalSpan.textContent = `/ ${pageEntries.length}`;
  nav.appendChild(totalSpan);

  const nextBtn = document.createElement("button");
  nextBtn.className = "btn";
  nextBtn.textContent = "↓";
  nextBtn.title = "Next page";
  nextBtn.onclick = () => scrollToPage(Math.min(pageEntries.length, currentPage + 1));
  nav.appendChild(nextBtn);

  const pdfBtn = document.createElement("button");
  pdfBtn.className = "btn btn-primary";
  pdfBtn.textContent = "Vector PDF ↗";
  pdfBtn.title = "Open full vector PDF in native Antigravity tab";
  if (!fullPdfUri || bridge?.standalone) {
    pdfBtn.classList.add("hidden");
  }
  pdfBtn.onclick = async () => {
    if (!fullPdfUri) return;
    try {
      await bridge.openNativeFileView(fullPdfUri);
    } catch {
      // Ignore if surface has no aux pane
    }
  };
  nav.appendChild(pdfBtn);

  deck.appendChild(nav);
  stageEl.innerHTML = "";
  stageEl.appendChild(deck);

  const annotator = createPageAnnotator(deck, {
    cacheId: meta.cacheId,
    fileMeta,
    bridge,
    stageEl,
    barHostEl: options.barHostEl || stageEl.parentElement,
    onCountChange: options.onAnnotationCountChange,
    onModeChange: options.onAnnotateModeChange,
    onToast: options.onToast
  });

  function applyPhase2Completion(sc) {
    if (disposed || !sc) return;
    if (sc.stage === "ready" && stageState !== "ready") {
      stageState = "ready";
      partialPill.classList.add("hidden");
      if (sc.pdfUri) {
        fullPdfUri = sc.pdfUri;
        if (!bridge?.standalone) pdfBtn.classList.remove("hidden");
      }
      if (Array.isArray(sc.pages) && sc.pages.length > 0) {
        pageEntries = sc.pages;
        totalSpan.textContent = `/ ${pageEntries.length}`;
        pageInput.max = String(pageEntries.length);

        // Trim extra trailing sheets if ComputeStatistics over-estimated slightly
        for (const [pNum, oldSheet] of sheetByPage.entries()) {
          if (pNum > pageEntries.length) {
            observer.unobserve(oldSheet);
            oldSheet.remove();
            sheetByPage.delete(pNum);
          }
        }
        outlineItems.length = pageEntries.length;

        for (const pg of pageEntries) {
          let sheet = sheetByPage.get(pg.page);
          if (!sheet) {
            sheet = createSheetForPage(pg, pageEntries.length);
            deck.insertBefore(sheet, nav);
            observer.observe(sheet);
          } else {
            const isLandscape = pg.width > pg.height;
            sheet.classList.toggle("native-page-landscape", isLandscape);
            sheet.classList.toggle("native-page-portrait", !isLandscape);
            sheet.style.aspectRatio = `${pg.width} / ${pg.height}`;
            const badge = sheet.querySelector(".native-page-num");
            if (badge) {
              badge.textContent = isLandscape
                ? `Page ${pg.page} / ${pageEntries.length} • Landscape`
                : `Page ${pg.page} / ${pageEntries.length}`;
            }
            outlineItems[pg.page - 1] = {
              id: `native-page-${pg.page}`,
              level: 1,
              text: isLandscape ? `Page ${pg.page} (Landscape)` : `Page ${pg.page}`,
              onSelect: () => scrollToPage(pg.page)
            };
          }
        }
        options.onOutlineUpdated?.(outlineItems);
      }
      if (pollTimer) {
        clearInterval(pollTimer);
        pollTimer = null;
      }
    }
  }

  if (stageState === "partial" && !bridge?.standalone) {
    pollTimer = setInterval(async () => {
      if (disposed || stageState === "ready") {
        clearInterval(pollTimer);
        pollTimer = null;
        return;
      }
      try {
        const res = await bridge.callServerTool("app_render_native_pages", {
          cacheId: meta.cacheId,
          pages: []
        });
        applyPhase2Completion(res?.structuredContent);
      } catch {
        // Ignore transient poll error
      }
    }, 750);
  }

  async function pumpQueue() {
    while (!disposed && activeWorkers < 2 && pendingQueue.length > 0) {
      const batch = pendingQueue.splice(0, 2);
      if (batch.length === 0) break;
      activeWorkers++;
      try {
        const res = await bridge.callServerTool("app_render_native_pages", {
          cacheId: meta.cacheId,
          pages: batch,
          scale: options.scale || 1.75
        });
        const sc = res?.structuredContent;
        if (res?.isError || !sc) {
          throw new Error(res?.content?.[0]?.text || "Page render error");
        }
        applyPhase2Completion(sc);
        if (!disposed && sc?.rendered) {
          for (const item of sc.rendered) {
            mountPageImage(item.page, item.base64);
          }
        }
      } catch {
        if (!disposed) {
          for (const p of batch) {
            const skel = sheetByPage.get(p)?.querySelector(".native-page-skeleton");
            if (skel) {
              skel.innerHTML = "";
              const retryBtn = document.createElement("button");
              retryBtn.className = "btn native-retry-btn";
              retryBtn.textContent = `第 ${p} 页渲染失败，点击重试`;
              retryBtn.onclick = () => {
                skel.textContent = `Rendering page ${p}…`;
                enqueuePage(p, true);
              };
              skel.appendChild(retryBtn);
            }
          }
        }
      } finally {
        for (const p of batch) inFlightPages.delete(p);
        activeWorkers--;
      }
    }
  }

  function enqueuePage(pNum, highPriority = false) {
    if (disposed || loadedPages.has(pNum)) return;
    if (inFlightPages.has(pNum)) {
      if (highPriority) {
        const idx = pendingQueue.indexOf(pNum);
        if (idx > 0) {
          pendingQueue.splice(idx, 1);
          pendingQueue.unshift(pNum);
        }
      }
      return;
    }
    inFlightPages.add(pNum);
    if (highPriority) pendingQueue.unshift(pNum);
    else pendingQueue.push(pNum);
    pumpQueue();
  }

  const observer = new IntersectionObserver(
    (entries) => {
      if (disposed) return;
      for (const entry of entries) {
        if (!entry.isIntersecting) continue;
        const pNum = Number(entry.target.dataset.page);
        if (pNum >= 1) enqueuePage(pNum);
      }
    },
    {
      root: stageEl,
      rootMargin: "900px 0px"
    }
  );

  for (const sheet of sheetByPage.values()) {
    observer.observe(sheet);
  }

  function scrollToPage(pageNum, behavior = "smooth") {
    const target = Math.max(1, Math.min(pageEntries.length, pageNum));
    enqueuePage(target, true);
    if (target + 1 <= pageEntries.length) enqueuePage(target + 1, true);
    const el = sheetByPage.get(target);
    if (el) {
      el.scrollIntoView({ behavior, block: "start" });
      currentPage = target;
      if (document.activeElement !== pageInput) {
        pageInput.value = String(target);
      }
    }
  }

  let scrollRaf = 0;
  function updateCurrentPageOnScroll() {
    if (disposed || scrollRaf) return;
    scrollRaf = requestAnimationFrame(() => {
      scrollRaf = 0;
      if (disposed) return;
      const stageRect = stageEl.getBoundingClientRect();
      const targetY = stageRect.top + stageEl.clientHeight * 0.3;
      let bestPage = currentPage;
      let bestDist = Infinity;
      for (const [pNum, sheet] of sheetByPage.entries()) {
        const rect = sheet.getBoundingClientRect();
        const mid = (rect.top + rect.bottom) / 2;
        const dist = Math.abs(mid - targetY);
        if (dist < bestDist) {
          bestDist = dist;
          bestPage = pNum;
        }
      }
      currentPage = bestPage;
      if (document.activeElement !== pageInput) {
        pageInput.value = String(bestPage);
      }
    });
  }
  stageEl.addEventListener("scroll", updateCurrentPageOnScroll, { passive: true });

  if (options.initialPage && options.initialPage > 1) {
    requestAnimationFrame(() => scrollToPage(options.initialPage, "auto"));
  }

  return {
    outline: outlineItems,
    getCurrentPage: () => currentPage,
    scrollToPage,
    toggleAnnotateMode: () => annotator.toggleMode(),
    getAnnotator: () => annotator,
    dispose: () => {
      disposed = true;
      if (pollTimer) {
        clearInterval(pollTimer);
        pollTimer = null;
      }
      observer.disconnect();
      stageEl.removeEventListener("scroll", updateCurrentPageOnScroll);
      if (scrollRaf) cancelAnimationFrame(scrollRaf);
      pendingQueue.length = 0;
      annotator.dispose();
      for (const u of blobUrls) URL.revokeObjectURL(u);
      blobUrls.length = 0;
    }
  };
}
