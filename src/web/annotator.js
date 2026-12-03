/**
 * Page Box-Selection & Visual Annotation Workbench (Zero-dependency)
 *
 * Lets users draw red boxes directly over native-layout pages, attach
 * 1-click "删除" or custom revision instructions next to the box, crop
 * Retina-resolution context-padded PNG snapshots via offscreen <canvas>,
 * and send structured checklists + snapshots straight to the AI assistant.
 */

export function createPageAnnotator(deckEl, options = {}) {
  const {
    bridge = null,
    fileMeta = {},
    barHostEl = null,
    stageEl = null,
    onCountChange = null,
    onModeChange = null,
    onToast = null
  } = options;

  let cacheId = options.cacheId || "";
  let disposed = false;
  let annotateMode = false;
  let seq = 1;
  const annotations = [];

  let dragState = null;
  let activePopover = null;
  let summaryExpanded = false;

  const summaryBar = document.createElement("section");
  summaryBar.className = "ann-summary-bar hidden";
  (barHostEl || deckEl).appendChild(summaryBar);

  function notify(msg) {
    onToast?.(msg);
  }

  function closePopover() {
    if (activePopover) {
      activePopover.remove();
      activePopover = null;
    }
    if (dragState?.draftEl) {
      dragState.draftEl.remove();
    }
    dragState = null;
  }

  function setMode(next) {
    if (disposed) return;
    annotateMode = Boolean(next);
    deckEl.classList.toggle("annotate-mode", annotateMode);
    if (!annotateMode && activePopover && activePopover.dataset.kind === "draft") {
      closePopover();
    }
    onModeChange?.(annotateMode);
  }

  function toggleMode() {
    setMode(!annotateMode);
    return annotateMode;
  }

  function formatSummaryLabel(ann, idx) {
    const num = idx + 1;
    if (ann.action === "delete") return `#${num} 删除`;
    const short = String(ann.comment || "").replace(/\s+/g, " ").trim();
    return `#${num} ${short.slice(0, 14)}${short.length > 14 ? "…" : ""}`;
  }

  function renderOverlays() {
    if (disposed) return;
    const oldBoxes = deckEl.querySelectorAll(".ann-box");
    for (const el of oldBoxes) el.remove();

    annotations.forEach((ann, idx) => {
      const sheet = deckEl.querySelector(`.native-page-sheet[data-page="${ann.page}"]`);
      if (!sheet) return;
      const box = document.createElement("div");
      box.className = `ann-box${ann.action === "delete" ? " ann-box-delete" : ""}`;
      box.style.left = `${ann.xPct.toFixed(2)}%`;
      box.style.top = `${ann.yPct.toFixed(2)}%`;
      box.style.width = `${ann.wPct.toFixed(2)}%`;
      box.style.height = `${ann.hPct.toFixed(2)}%`;
      box.title = ann.comment || "点击编辑或删除批注";

      const badge = document.createElement("span");
      badge.className = `ann-badge${ann.yPct < 4 ? " ann-badge-inside" : ""}`;
      badge.textContent = formatSummaryLabel(ann, idx);
      box.appendChild(badge);

      box.addEventListener("pointerdown", (ev) => {
        ev.stopPropagation();
      });
      box.addEventListener("click", (ev) => {
        ev.stopPropagation();
        openAnnotationPopover({
          existing: ann,
          anchorRect: box.getBoundingClientRect(),
          sheet
        });
      });

      sheet.appendChild(box);
    });

    onCountChange?.(annotations.length);
    renderSummaryBar();
  }

  async function captureAnnotationSnapshot(sheet, ann, indexNum) {
    if (!sheet || !cacheId || bridge?.standalone) return null;
    const img = sheet.querySelector("img.native-page-img");
    if (!img || !img.complete || img.naturalWidth < 10 || img.naturalHeight < 10) {
      return null;
    }

    const nw = img.naturalWidth;
    const nh = img.naturalHeight;

    // 10% context padding around the selected red box
    const padX = Math.max(6, ann.wPct * 0.25);
    const padY = Math.max(5, ann.hPct * 0.35);
    const cropX1 = Math.max(0, ann.xPct - padX);
    const cropY1 = Math.max(0, ann.yPct - padY);
    const cropX2 = Math.min(100, ann.xPct + ann.wPct + padX);
    const cropY2 = Math.min(100, ann.yPct + ann.hPct + padY);

    const sx = Math.floor((cropX1 / 100) * nw);
    const sy = Math.floor((cropY1 / 100) * nh);
    const sw = Math.max(20, Math.ceil(((cropX2 - cropX1) / 100) * nw));
    const sh = Math.max(20, Math.ceil(((cropY2 - cropY1) / 100) * nh));

    const maxW = 1200;
    const scale = sw > maxW ? maxW / sw : 1;
    const dw = Math.max(1, Math.round(sw * scale));
    const dh = Math.max(1, Math.round(sh * scale));

    const canvas = document.createElement("canvas");
    canvas.width = dw;
    canvas.height = dh;
    const ctx = canvas.getContext("2d");
    if (!ctx) return null;

    ctx.fillStyle = "#ffffff";
    ctx.fillRect(0, 0, dw, dh);
    ctx.drawImage(img, sx, sy, sw, sh, 0, 0, dw, dh);

    const bx = ((ann.xPct - cropX1) / (cropX2 - cropX1)) * dw;
    const by = ((ann.yPct - cropY1) / (cropY2 - cropY1)) * dh;
    const bw = (ann.wPct / (cropX2 - cropX1)) * dw;
    const bh = (ann.hPct / (cropY2 - cropY1)) * dh;

    ctx.fillStyle = "rgba(239, 68, 68, 0.08)";
    ctx.fillRect(bx, by, bw, bh);
    ctx.lineWidth = Math.max(2, Math.round(3 * Math.min(1, scale + 0.25)));
    ctx.strokeStyle = "#ef4444";
    ctx.strokeRect(bx, by, bw, bh);

    // Draw crisp corner index pill (#1, #2, ...)
    const tagText = ann.action === "delete" ? `#${indexNum} 删除` : `#${indexNum}`;
    ctx.font = "bold 13px sans-serif";
    const textW = ctx.measureText(tagText).width;
    const pillW = textW + 12;
    const pillH = 20;
    const pillX = Math.max(2, Math.min(dw - pillW - 2, bx));
    const pillY = by >= pillH + 2 ? by - pillH - 2 : by + 2;
    ctx.fillStyle = "#ef4444";
    ctx.fillRect(pillX, pillY, pillW, pillH);
    ctx.fillStyle = "#ffffff";
    ctx.fillText(tagText, pillX + 6, pillY + 14);

    const dataUrl = canvas.toDataURL("image/png");
    const base64 = dataUrl.replace(/^data:image\/png;base64,/, "");

    try {
      const res = await bridge.callServerTool("app_save_annotation_snapshot", {
        cacheId,
        id: ann.id,
        base64
      });
      const sc = res?.structuredContent;
      if (sc?.uri) {
        return { uri: sc.uri, path: sc.path || "" };
      }
    } catch {
      // Non-fatal if snapshot storage fails
    }
    return null;
  }

  function buildMarkdownChecklist() {
    const fileRef = fileMeta?.path || fileMeta?.name || "当前文档";
    const lines = [
      `请根据以下文档批注修改 \`${fileRef}\`${annotations.some((a) => a.snapshotPath) ? "（已附带红框局部截图，请用 read_file 查看截图精准定位后逐条修改）" : ""}：`,
      ""
    ];

    annotations.forEach((ann, idx) => {
      const x1 = Math.round(ann.xPct);
      const y1 = Math.round(ann.yPct);
      const x2 = Math.round(ann.xPct + ann.wPct);
      const y2 = Math.round(ann.yPct + ann.hPct);
      const orient = ann.isLandscape ? "（横版）" : "";
      const tag = ann.action === "delete" ? "**【删除】** " : "";
      lines.push(
        `${idx + 1}. **第 ${ann.page} 页${orient}**（区域 ${x1}%, ${y1}% — ${x2}%, ${y2}%）：${tag}${ann.comment}`
      );
      if (ann.snapshotPath) {
        lines.push(`   - 红框局部截图：\`${ann.snapshotPath}\``);
      }
    });

    return lines.join("\n");
  }

  function renderSummaryBar() {
    if (annotations.length === 0) {
      summaryBar.classList.add("hidden");
      summaryBar.innerHTML = "";
      return;
    }

    summaryBar.classList.remove("hidden");
    summaryBar.innerHTML = "";

    if (summaryExpanded) {
      const list = document.createElement("div");
      list.className = "ann-summary-list";
      annotations.forEach((ann, idx) => {
        const row = document.createElement("div");
        row.className = "ann-summary-item";

        const goBtn = document.createElement("button");
        goBtn.className = "ann-summary-go";
        goBtn.textContent = `#${idx + 1} · P${ann.page} · ${ann.action === "delete" ? "【删除】" : ""}${ann.comment}`;
        goBtn.onclick = () => {
          const sheet = deckEl.querySelector(`.native-page-sheet[data-page="${ann.page}"]`);
          sheet?.scrollIntoView({ behavior: "smooth", block: "center" });
        };

        const delBtn = document.createElement("button");
        delBtn.className = "btn";
        delBtn.textContent = "移除";
        delBtn.onclick = () => {
          annotations.splice(idx, 1);
          renderOverlays();
        };

        row.appendChild(goBtn);
        row.appendChild(delBtn);
        list.appendChild(row);
      });
      summaryBar.appendChild(list);
    }

    const row = document.createElement("div");
    row.className = "ann-summary-controls";

    const pagesSet = Array.from(new Set(annotations.map((a) => `P${a.page}`))).join(", ");
    const infoBtn = document.createElement("button");
    infoBtn.className = "ann-summary-toggle";
    infoBtn.textContent = `${summaryExpanded ? "▾" : "▸"} 已标注 ${annotations.length} 处 (${pagesSet})`;
    infoBtn.onclick = () => {
      summaryExpanded = !summaryExpanded;
      renderSummaryBar();
    };
    row.appendChild(infoBtn);

    const actions = document.createElement("div");
    actions.className = "selection-actions";

    const clearBtn = document.createElement("button");
    clearBtn.className = "btn";
    clearBtn.textContent = "清空";
    clearBtn.onclick = () => {
      clearAll();
      notify("已清空全部批注");
    };
    actions.appendChild(clearBtn);

    const canAttach = Boolean(bridge?.hostCapabilities?.updateModelContext || bridge?.standalone);
    const canMsg = Boolean(bridge?.hostCapabilities?.message || bridge?.standalone);

    async function ensureSnapshotsReady() {
      const jobs = annotations.map((a) => a._snapPromise).filter(Boolean);
      if (jobs.length > 0) {
        await Promise.allSettled(jobs);
      }
    }

    const copyBtn = document.createElement("button");
    copyBtn.className = canAttach || canMsg ? "btn" : "btn btn-primary";
    copyBtn.textContent = "📋 复制清单";
    copyBtn.onclick = async () => {
      await ensureSnapshotsReady();
      const md = buildMarkdownChecklist();
      try {
        await navigator.clipboard.writeText(md);
        notify("已复制批注修改清单到剪贴板");
      } catch {
        const ta = document.createElement("textarea");
        ta.value = md;
        ta.style.position = "fixed";
        ta.style.opacity = "0";
        document.body.appendChild(ta);
        ta.select();
        document.execCommand("copy");
        ta.remove();
        notify("已复制批注修改清单");
      }
    };
    actions.appendChild(copyBtn);

    if (canAttach) {
      const attachBtn = document.createElement("button");
      attachBtn.className = "btn";
      attachBtn.textContent = "📎 附带到下条消息";
      attachBtn.onclick = async () => {
        await ensureSnapshotsReady();
        const md = buildMarkdownChecklist();
        const extraBlocks = annotations
          .filter((a) => a.snapshotUri)
          .map((a, i) => ({
            type: "resource_link",
            uri: a.snapshotUri,
            name: `annotation-p${a.page}-${i + 1}.png`,
            mimeType: "image/png"
          }));
        try {
          await bridge.updateModelContext(
            md,
            { file: fileMeta?.path, annotationCount: annotations.length },
            extraBlocks
          );
          for (const a of annotations) a.sent = true;
          notify("已将批注清单与红框截图附带到下一条消息");
        } catch (err) {
          notify(err?.message || "当前页面不支持附带上下文");
        }
      };
      actions.appendChild(attachBtn);
    }

    if (canMsg) {
      const sendBtn = document.createElement("button");
      sendBtn.className = "btn btn-primary";
      sendBtn.textContent = "🚀 发给 AI 修改";
      sendBtn.onclick = async () => {
        await ensureSnapshotsReady();
        const md = buildMarkdownChecklist();
        try {
          await bridge.sendMessage(md);
          for (const a of annotations) a.sent = true;
          notify("已发送批注清单给 AI");
        } catch (err) {
          notify(err?.message || "当前页面不支持直接发消息");
        }
      };
      actions.appendChild(sendBtn);
    }

    row.appendChild(actions);
    summaryBar.appendChild(row);
  }

  function positionPopover(pop, anchorRect) {
    const pad = 10;
    const popW = 286;
    const popH = 190;
    let left = anchorRect.right + 10;
    let top = anchorRect.top;

    if (left + popW > window.innerWidth - pad) {
      left = anchorRect.left - popW - 10;
    }
    if (left < pad) {
      left = Math.max(pad, Math.min(window.innerWidth - popW - pad, anchorRect.left));
      top = anchorRect.bottom + 8;
    }
    if (top + popH > window.innerHeight - pad) {
      top = Math.max(pad, window.innerHeight - popH - pad);
    }
    pop.style.left = `${Math.round(left)}px`;
    pop.style.top = `${Math.round(top)}px`;
  }

  function openAnnotationPopover({ draft = null, existing = null, anchorRect, sheet }) {
    closePopover();

    const target = existing || draft;
    const pop = document.createElement("div");
    pop.className = "ann-popover";
    pop.dataset.kind = existing ? "edit" : "draft";

    const hdr = document.createElement("div");
    hdr.className = "ann-popover-hdr";
    const title = document.createElement("span");
    title.textContent = existing ? `第 ${target.page} 页 · 编辑批注` : `第 ${target.page} 页 · 添加批注`;
    const closeBtn = document.createElement("button");
    closeBtn.className = "btn ann-close-btn";
    closeBtn.textContent = "×";
    closeBtn.onclick = () => closePopover();
    hdr.appendChild(title);
    hdr.appendChild(closeBtn);
    pop.appendChild(hdr);

    const chips = document.createElement("div");
    chips.className = "ann-chips";

    async function commitAnnotation(action, commentText) {
      const cleanComment = String(commentText || "").trim() || (action === "delete" ? "删除此处内容" : "");
      if (!cleanComment) {
        notify("请填写修改建议或直接点「删除」");
        return;
      }

      if (existing) {
        const actionChanged = existing.action !== action;
        existing.action = action;
        existing.comment = cleanComment;
        existing.sent = false;
        const editIdx = annotations.indexOf(existing) + 1;
        closePopover();
        renderOverlays();
        if (actionChanged && sheet && editIdx >= 1) {
          existing._snapPromise = captureAnnotationSnapshot(sheet, existing, editIdx).then(
            (snap) => {
              if (snap && !disposed) {
                existing.snapshotUri = snap.uri;
                existing.snapshotPath = snap.path;
              }
            }
          );
          await existing._snapPromise;
        }
        return;
      }

      const id = `ann-${seq++}`;
      const sheetRect = sheet?.getBoundingClientRect();
      const newAnn = {
        id,
        page: draft.page,
        isLandscape: Boolean(sheetRect && sheetRect.width > sheetRect.height),
        xPct: draft.xPct,
        yPct: draft.yPct,
        wPct: draft.wPct,
        hPct: draft.hPct,
        action,
        comment: cleanComment,
        snapshotUri: "",
        snapshotPath: "",
        _snapPromise: null,
        sent: false
      };
      annotations.push(newAnn);
      const idxNum = annotations.length;
      closePopover();
      renderOverlays();

      newAnn._snapPromise = captureAnnotationSnapshot(sheet, newAnn, idxNum).then((snap) => {
        if (snap && !disposed) {
          newAnn.snapshotUri = snap.uri;
          newAnn.snapshotPath = snap.path;
        }
      });
      await newAnn._snapPromise;
    }

    // 1-click immediate Delete shortcut
    const delChip = document.createElement("button");
    delChip.className = "ann-chip ann-chip-danger";
    delChip.textContent = "🗑️ 删除";
    delChip.title = "一键标注为删除此处内容并立即保存";
    delChip.onclick = () => commitAnnotation("delete", "删除此处内容");
    chips.appendChild(delChip);

    const presets = [
      { label: "✏️ 精简重写", prefix: "精简重写此处内容：" },
      { label: "📐 调排版", prefix: "调整此处排版格式：" },
      { label: "📊 核对数据", prefix: "核对并修正此处数据/图表：" }
    ];
    const textarea = document.createElement("textarea");
    textarea.className = "ann-input";
    textarea.rows = 3;
    textarea.placeholder = "写出具体修改建议（Enter 保存，Shift+Enter 换行）…";
    if (existing) {
      textarea.value = existing.comment || "";
    }

    for (const p of presets) {
      const chip = document.createElement("button");
      chip.className = "ann-chip";
      chip.textContent = p.label;
      chip.onclick = () => {
        const cur = textarea.value.trim();
        textarea.value = cur ? `${p.prefix}${cur}` : p.prefix;
        textarea.focus();
        textarea.setSelectionRange(textarea.value.length, textarea.value.length);
      };
      chips.appendChild(chip);
    }

    pop.appendChild(chips);
    pop.appendChild(textarea);

    const footer = document.createElement("div");
    footer.className = "ann-popover-footer";

    if (existing) {
      const removeBtn = document.createElement("button");
      removeBtn.className = "btn ann-chip-danger";
      removeBtn.textContent = "移除批注";
      removeBtn.onclick = () => {
        const idx = annotations.indexOf(existing);
        if (idx >= 0) annotations.splice(idx, 1);
        closePopover();
        renderOverlays();
      };
      footer.appendChild(removeBtn);
    }

    const spacer = document.createElement("div");
    spacer.style.flex = "1";
    footer.appendChild(spacer);

    const cancelBtn = document.createElement("button");
    cancelBtn.className = "btn";
    cancelBtn.textContent = "取消";
    cancelBtn.onclick = () => closePopover();
    footer.appendChild(cancelBtn);

    const saveBtn = document.createElement("button");
    saveBtn.className = "btn btn-primary";
    saveBtn.textContent = "保存";
    saveBtn.onclick = () => commitAnnotation("edit", textarea.value);
    footer.appendChild(saveBtn);

    pop.appendChild(footer);
    document.body.appendChild(pop);
    activePopover = pop;
    positionPopover(pop, anchorRect);

    textarea.addEventListener("keydown", (ev) => {
      if (ev.key === "Enter" && !ev.shiftKey) {
        ev.preventDefault();
        commitAnnotation("edit", textarea.value);
      } else if (ev.key === "Escape") {
        ev.preventDefault();
        closePopover();
      }
    });

    requestAnimationFrame(() => textarea.focus());
  }

  function onPointerDown(ev) {
    if (disposed || ev.button !== 0) return;
    if (!annotateMode && !ev.altKey) return;
    if (ev.target.closest?.(".ann-box, .ann-popover, .native-nav-bar, .ann-summary-bar")) {
      return;
    }
    const sheet = ev.target.closest?.(".native-page-sheet");
    if (!sheet) return;

    ev.preventDefault();
    closePopover();

    const rect = sheet.getBoundingClientRect();
    if (rect.width < 20 || rect.height < 20) return;

    const startX = Math.max(0, Math.min(100, ((ev.clientX - rect.left) / rect.width) * 100));
    const startY = Math.max(0, Math.min(100, ((ev.clientY - rect.top) / rect.height) * 100));

    const draftEl = document.createElement("div");
    draftEl.className = "ann-draft-box";
    draftEl.style.left = `${startX}%`;
    draftEl.style.top = `${startY}%`;
    draftEl.style.width = "0%";
    draftEl.style.height = "0%";
    sheet.appendChild(draftEl);

    dragState = {
      sheet,
      rect,
      page: Number(sheet.dataset.page || 1),
      startX,
      startY,
      curX: startX,
      curY: startY,
      draftEl
    };
  }

  function onPointerMove(ev) {
    if (!dragState || disposed) return;
    const { rect, startX, startY, draftEl } = dragState;
    const curX = Math.max(0, Math.min(100, ((ev.clientX - rect.left) / rect.width) * 100));
    const curY = Math.max(0, Math.min(100, ((ev.clientY - rect.top) / rect.height) * 100));
    dragState.curX = curX;
    dragState.curY = curY;

    const x = Math.min(startX, curX);
    const y = Math.min(startY, curY);
    const w = Math.abs(curX - startX);
    const h = Math.abs(curY - startY);
    draftEl.style.left = `${x.toFixed(2)}%`;
    draftEl.style.top = `${y.toFixed(2)}%`;
    draftEl.style.width = `${w.toFixed(2)}%`;
    draftEl.style.height = `${h.toFixed(2)}%`;
  }

  function onPointerUp() {
    if (!dragState || disposed) return;
    const { sheet, page, startX, startY, curX, curY, draftEl } = dragState;
    const xPct = Math.min(startX, curX);
    const yPct = Math.min(startY, curY);
    const wPct = Math.abs(curX - startX);
    const hPct = Math.abs(curY - startY);

    if (wPct < 1.5 || hPct < 1.5) {
      draftEl.remove();
      dragState = null;
      return;
    }

    const anchorRect = draftEl.getBoundingClientRect();
    dragState = { draftEl };
    openAnnotationPopover({
      draft: { page, xPct, yPct, wPct, hPct },
      anchorRect,
      sheet
    });
  }

  function onKeyDown(ev) {
    if (disposed || ev.key !== "Escape") return;
    if (activePopover) {
      closePopover();
    } else if (annotateMode) {
      setMode(false);
    }
  }

  function onOutsidePointerDown(ev) {
    if (disposed || !activePopover) return;
    if (ev.target.closest?.(".ann-popover, .ann-box")) return;
    closePopover();
  }

  function onStageScroll() {
    if (disposed || !activePopover) return;
    closePopover();
  }

  deckEl.addEventListener("pointerdown", onPointerDown);
  window.addEventListener("pointerdown", onOutsidePointerDown);
  window.addEventListener("pointermove", onPointerMove);
  window.addEventListener("pointerup", onPointerUp);
  window.addEventListener("keydown", onKeyDown);
  stageEl?.addEventListener("scroll", onStageScroll, { passive: true });

  function clearAll() {
    closePopover();
    annotations.length = 0;
    renderOverlays();
  }

  return {
    setMode,
    toggleMode,
    isModeOn: () => annotateMode,
    getCount: () => annotations.length,
    hasUnsent: () => annotations.some((a) => !a.sent),
    hasSent: () => annotations.some((a) => a.sent),
    clearAll,
    updateCacheId: (nextId) => {
      if (nextId) cacheId = nextId;
    },
    dispose: () => {
      disposed = true;
      closePopover();
      deckEl.removeEventListener("pointerdown", onPointerDown);
      window.removeEventListener("pointerdown", onOutsidePointerDown);
      window.removeEventListener("pointermove", onPointerMove);
      window.removeEventListener("pointerup", onPointerUp);
      window.removeEventListener("keydown", onKeyDown);
      stageEl?.removeEventListener("scroll", onStageScroll);
      summaryBar.remove();
    }
  };
}
