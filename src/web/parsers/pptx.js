/**
 * OOXML Presentation (.pptx) Renderer
 * Supports Single-Slide Deck Mode (←/→ navigation & Speaker Notes) and Waterfall Mode,
 * honoring presentation.xml slide order, slideLayout placeholder inheritance,
 * grpSp group shape coordinates, theme1.xml colors, tables, and embedded images.
 */

import {
  openZipArchive,
  parseRelsXml,
  parseThemeColorScheme,
  findFirstLocal,
  attrVal
} from "../zip.js";

function extractXfrm(node) {
  const xfrm = findFirstLocal(node, "xfrm");
  if (!xfrm) return null;
  const off = findFirstLocal(xfrm, "off");
  const ext = findFirstLocal(xfrm, "ext");
  const chOff = findFirstLocal(xfrm, "chOff");
  const chExt = findFirstLocal(xfrm, "chExt");
  if (!off && !ext) return null;
  return {
    x: Number(off?.getAttribute("x") ?? 0),
    y: Number(off?.getAttribute("y") ?? 0),
    cx: Number(ext?.getAttribute("cx") ?? 0),
    cy: Number(ext?.getAttribute("cy") ?? 0),
    chX: Number(chOff?.getAttribute("x") ?? 0),
    chY: Number(chOff?.getAttribute("y") ?? 0),
    chCx: Number(chExt?.getAttribute("cx") ?? 0),
    chCy: Number(chExt?.getAttribute("cy") ?? 0)
  };
}

function parseLayoutPlaceholders(layoutXml) {
  const map = new Map();
  if (!layoutXml) return map;
  const spTree = findFirstLocal(layoutXml, "spTree");
  if (!spTree) return map;
  for (const child of spTree.children) {
    if (child.localName !== "sp" && child.localName !== "pic") continue;
    const ph = findFirstLocal(child, "ph");
    if (!ph) continue;
    const phType = ph.getAttribute("type") || "";
    const phIdx = ph.getAttribute("idx") || "";
    const box = extractXfrm(child);
    if (!box) continue;
    if (phIdx) map.set(`idx:${phIdx}`, box);
    if (phType && !map.has(`type:${phType}`)) map.set(`type:${phType}`, box);
  }
  return map;
}

export async function renderPptx(bytes, stageEl, options = {}) {
  const zip = await openZipArchive(bytes);
  const presXml = await zip.readXml("ppt/presentation.xml");
  const presRels = parseRelsXml(
    await zip.readXml("ppt/_rels/presentation.xml.rels"),
    "ppt/presentation.xml"
  );
  const themeColors = parseThemeColorScheme(await zip.readXml("ppt/theme/theme1.xml"));

  let slideCx = 12192000;
  let slideCy = 6858000;
  let slidePaths = [];

  if (presXml) {
    const sldSz = findFirstLocal(presXml, "sldSz");
    if (sldSz) {
      slideCx = Number(sldSz.getAttribute("cx") || slideCx);
      slideCy = Number(sldSz.getAttribute("cy") || slideCy);
    }
    const sldIdLst = findFirstLocal(presXml, "sldIdLst");
    if (sldIdLst) {
      for (const sldId of sldIdLst.children) {
        if (sldId.localName !== "sldId") continue;
        const rId = attrVal(sldId, "id");
        const rel = rId ? presRels.get(rId) : null;
        if (rel?.target && zip.has(rel.target)) {
          slidePaths.push(rel.target);
        }
      }
    }
  }

  if (!slidePaths.length) {
    slidePaths = zip
      .entries()
      .filter((k) => /^ppt\/slides\/slide\d+\.xml$/.test(k))
      .sort((a, b) => {
        const na = Number(a.match(/slide(\d+)\.xml/)[1]);
        const nb = Number(b.match(/slide(\d+)\.xml/)[1]);
        return na - nb;
      });
  }

  const aspectPct = Math.max(45, Math.min(80, (slideCy / slideCx) * 100));
  const layoutCache = new Map();
  const slidesData = [];

  async function getLayoutMap(layoutPath) {
    if (!layoutPath) return new Map();
    if (!layoutCache.has(layoutPath)) {
      const xml = await zip.readXml(layoutPath);
      layoutCache.set(layoutPath, parseLayoutPlaceholders(xml));
    }
    return layoutCache.get(layoutPath);
  }

  function resolveColor(rPr) {
    if (!rPr) return "";
    const srgb = findFirstLocal(rPr, "srgbClr");
    if (srgb?.getAttribute("val")) return `#${srgb.getAttribute("val")}`;
    const scheme = findFirstLocal(rPr, "schemeClr");
    const schemeVal = scheme?.getAttribute("val");
    if (schemeVal && themeColors.has(schemeVal)) return themeColors.get(schemeVal);
    return "";
  }

  for (let i = 0; i < slidePaths.length; i++) {
    const sPath = slidePaths[i];
    const sXml = await zip.readXml(sPath);
    if (!sXml) continue;

    const relMap = parseRelsXml(
      await zip.readXml(`ppt/slides/_rels/${sPath.split("/").pop()}.rels`),
      sPath
    );

    let layoutPath = null;
    let notesPath = null;
    for (const rel of relMap.values()) {
      if (!layoutPath && rel.type.endsWith("/slideLayout")) layoutPath = rel.target;
      if (!notesPath && rel.type.endsWith("/notesSlide")) notesPath = rel.target;
    }
    const layoutPlaceholders = await getLayoutMap(layoutPath);

    const shapes = [];
    let slideTitle = "";

    async function collectShapes(parentNode, transform) {
      for (const child of parentNode.children) {
        const ln = child.localName;
        if (ln === "grpSp") {
          const grpBox = extractXfrm(child);
          let nextTransform = transform;
          if (grpBox && grpBox.cx > 0 && grpBox.cy > 0) {
            const chCx = grpBox.chCx || grpBox.cx;
            const chCy = grpBox.chCy || grpBox.cy;
            nextTransform = {
              x: transform.x + ((grpBox.x - transform.chX) * transform.scaleX),
              y: transform.y + ((grpBox.y - transform.chY) * transform.scaleY),
              chX: grpBox.chX,
              chY: grpBox.chY,
              scaleX: transform.scaleX * (grpBox.cx / chCx),
              scaleY: transform.scaleY * (grpBox.cy / chCy)
            };
          }
          await collectShapes(child, nextTransform);
          continue;
        }
        if (ln !== "sp" && ln !== "pic" && ln !== "graphicFrame") continue;

        const ph = findFirstLocal(child, "ph");
        const phType = ph ? ph.getAttribute("type") || "" : "";
        const phIdx = ph ? ph.getAttribute("idx") || "" : "";
        const isTitle = phType === "title" || phType === "ctrTitle";

        let box = extractXfrm(child);
        if (!box && ph) {
          box =
            (phIdx && layoutPlaceholders.get(`idx:${phIdx}`)) ||
            (phType && layoutPlaceholders.get(`type:${phType}`)) ||
            null;
        }

        const rawX = box ? transform.x + (box.x - transform.chX) * transform.scaleX : slideCx * 0.06;
        const rawY = box
          ? transform.y + (box.y - transform.chY) * transform.scaleY
          : slideCy * (0.08 + shapes.length * 0.16);
        const rawW = box && box.cx > 0 ? box.cx * transform.scaleX : slideCx * 0.88;
        const rawH = box && box.cy > 0 ? box.cy * transform.scaleY : slideCy * 0.18;

        const xPct = (rawX / slideCx) * 100;
        const yPct = (rawY / slideCy) * 100;
        const wPct = (rawW / slideCx) * 100;
        const hPct = (rawH / slideCy) * 100;

        if (ln === "pic") {
          const blip = findFirstLocal(child, "blip");
          const embedId = blip ? attrVal(blip, "embed") : null;
          const mediaRel = embedId ? relMap.get(embedId) : null;
          if (mediaRel && !mediaRel.external) {
            const mediaName = mediaRel.target.split("/").pop() || "image";
            if (/\.(emf|wmf|tiff?)$/i.test(mediaName)) {
              shapes.push({ type: "vector", xPct, yPct, wPct, hPct, mediaName });
            } else {
              const imgUrl = await zip.readBlobUrl(mediaRel.target);
              if (imgUrl) {
                shapes.push({ type: "image", xPct, yPct, wPct, hPct, imgUrl });
              }
            }
          }
          continue;
        }

        if (ln === "graphicFrame") {
          const tbl = findFirstLocal(child, "tbl");
          if (tbl) {
            const rows = [];
            for (const tr of tbl.children) {
              if (tr.localName !== "tr") continue;
              const cells = [];
              for (const tc of tr.children) {
                if (tc.localName !== "tc") continue;
                cells.push((tc.textContent || "").trim());
              }
              rows.push(cells);
            }
            shapes.push({ type: "table", xPct, yPct, wPct, hPct, rows });
          }
          continue;
        }

        const paragraphs = [];
        const txBody = findFirstLocal(child, "txBody");
        if (txBody) {
          for (const p of txBody.children) {
            if (p.localName !== "p") continue;
            const pPr = findFirstLocal(p, "pPr");
            const lvl = Number(pPr?.getAttribute("lvl") || 0);
            const algn = pPr?.getAttribute("algn") || "";
            const hasBullet = Boolean(
              pPr && (findFirstLocal(pPr, "buChar") || findFirstLocal(pPr, "buAutoNum"))
            );

            const runs = [];
            for (const r of p.children) {
              if (r.localName !== "r" && r.localName !== "fld") continue;
              const rPr = findFirstLocal(r, "rPr");
              const tEl = findFirstLocal(r, "t");
              const txt = tEl?.textContent || "";
              if (!txt) continue;

              const szHundredths = Number(rPr?.getAttribute("sz") || 0);
              runs.push({
                text: txt,
                bold: rPr?.getAttribute("b") === "1" || isTitle,
                italic: rPr?.getAttribute("i") === "1",
                fontSizePx:
                  szHundredths > 0
                    ? Math.round((szHundredths / 100) * 0.95)
                    : isTitle
                      ? 24
                      : 14,
                color: resolveColor(rPr)
              });
            }

            const fullText = runs.map((r) => r.text).join("").trim();
            if (fullText && !slideTitle) slideTitle = fullText;
            if (runs.length) {
              paragraphs.push({ lvl, algn, hasBullet, runs });
            }
          }
        }

        if (paragraphs.length) {
          shapes.push({ type: "text", isTitle, xPct, yPct, wPct, hPct, paragraphs });
        }
      }
    }

    const spTree = findFirstLocal(sXml, "spTree");
    if (spTree) {
      await collectShapes(spTree, {
        x: 0,
        y: 0,
        chX: 0,
        chY: 0,
        scaleX: 1,
        scaleY: 1
      });
    }

    let notesText = "";
    const resolvedNotes = notesPath || `ppt/notesSlides/notesSlide${i + 1}.xml`;
    const notesXml = await zip.readXml(resolvedNotes);
    if (notesXml) {
      const noteParts = [];
      for (const t of notesXml.getElementsByTagName("*")) {
        if (t.localName === "t") {
          const v = (t.textContent || "").trim();
          if (v && v !== String(i + 1)) noteParts.push(v);
        }
      }
      notesText = noteParts.join(" ");
    }

    slidesData.push({
      index: i + 1,
      title: slideTitle || `Slide ${i + 1}`,
      shapes,
      notesText
    });
  }

  let currentSlide = Math.max(
    0,
    Math.min(slidesData.length - 1, (options.initialSlide || 1) - 1)
  );
  let waterfallMode = false;

  const container = document.createElement("div");
  container.className = "pptx-layout";

  function buildSlideCard(slide) {
    const card = document.createElement("section");
    card.className = "pptx-slide-card";
    card.id = `pptx-slide-${slide.index}`;

    const canvas = document.createElement("div");
    canvas.className = "pptx-canvas";
    canvas.style.paddingTop = `${aspectPct}%`;

    for (const sh of slide.shapes) {
      const box = document.createElement("div");
      box.className = "pptx-shape";
      box.style.left = `${Math.max(0, Math.min(96, sh.xPct))}%`;
      box.style.top = `${Math.max(0, Math.min(96, sh.yPct))}%`;
      box.style.width = `${Math.max(8, Math.min(100, sh.wPct))}%`;
      box.style.maxHeight = `${Math.max(10, Math.min(100, sh.hPct + 8))}%`;

      if (sh.type === "image") {
        const img = document.createElement("img");
        img.src = sh.imgUrl;
        img.style.width = "100%";
        img.style.height = "100%";
        img.style.objectFit = "contain";
        box.appendChild(img);
      } else if (sh.type === "vector") {
        const badge = document.createElement("span");
        badge.className = "docx-vector-badge";
        badge.textContent = `[Embedded vector graphic: ${sh.mediaName}]`;
        box.appendChild(badge);
      } else if (sh.type === "table") {
        const tbl = document.createElement("table");
        tbl.className = "docx-table";
        sh.rows.forEach((r, ri) => {
          const tr = document.createElement("tr");
          r.forEach((cellText) => {
            const td = document.createElement(ri === 0 ? "th" : "td");
            td.textContent = cellText;
            tr.appendChild(td);
          });
          tbl.appendChild(tr);
        });
        box.appendChild(tbl);
      } else if (sh.type === "text") {
        for (const p of sh.paragraphs) {
          const pEl = document.createElement("div");
          pEl.style.marginBottom = "4px";
          pEl.style.paddingLeft = `${p.lvl * 16}px`;
          if (p.algn === "ctr") pEl.style.textAlign = "center";
          else if (p.algn === "r") pEl.style.textAlign = "right";

          if (p.hasBullet && !sh.isTitle) {
            const b = document.createElement("span");
            b.textContent = "• ";
            pEl.appendChild(b);
          }

          for (const run of p.runs) {
            const sp = document.createElement("span");
            sp.textContent = run.text;
            sp.style.fontSize = `${run.fontSizePx}px`;
            if (run.bold) sp.style.fontWeight = "700";
            if (run.italic) sp.style.fontStyle = "italic";
            if (run.color) sp.style.color = run.color;
            pEl.appendChild(sp);
          }
          box.appendChild(pEl);
        }
      }

      canvas.appendChild(box);
    }

    card.appendChild(canvas);
    if (slide.notesText) {
      const notes = document.createElement("div");
      notes.className = "pptx-notes";
      notes.textContent = `Speaker Notes: ${slide.notesText}`;
      card.appendChild(notes);
    }
    return card;
  }

  function renderView() {
    container.innerHTML = "";
    if (!slidesData.length) {
      const empty = document.createElement("div");
      empty.textContent = "Presentation contains no slides.";
      container.appendChild(empty);
      return;
    }

    if (waterfallMode) {
      for (const s of slidesData) {
        container.appendChild(buildSlideCard(s));
      }
    } else {
      container.appendChild(buildSlideCard(slidesData[currentSlide]));
    }

    const nav = document.createElement("div");
    nav.className = "pptx-nav-bar";

    if (!waterfallMode) {
      const prevBtn = document.createElement("button");
      prevBtn.className = "btn";
      prevBtn.textContent = "← Prev";
      prevBtn.disabled = currentSlide === 0;
      prevBtn.onclick = () => {
        if (currentSlide > 0) {
          currentSlide--;
          renderView();
          options.onRender?.();
        }
      };

      const indicator = document.createElement("span");
      indicator.style.fontWeight = "600";
      indicator.textContent = `Slide ${currentSlide + 1} / ${slidesData.length}`;

      const nextBtn = document.createElement("button");
      nextBtn.className = "btn";
      nextBtn.textContent = "Next →";
      nextBtn.disabled = currentSlide >= slidesData.length - 1;
      nextBtn.onclick = () => {
        if (currentSlide < slidesData.length - 1) {
          currentSlide++;
          renderView();
          options.onRender?.();
        }
      };

      nav.appendChild(prevBtn);
      nav.appendChild(indicator);
      nav.appendChild(nextBtn);
    }

    const modeBtn = document.createElement("button");
    modeBtn.className = `btn${waterfallMode ? " active" : ""}`;
    modeBtn.textContent = waterfallMode ? "Single Slide Mode" : "Waterfall All Slides";
    modeBtn.onclick = () => {
      waterfallMode = !waterfallMode;
      renderView();
      options.onRender?.();
    };
    nav.appendChild(modeBtn);
    container.appendChild(nav);
  }

  const keyHandler = (ev) => {
    if (waterfallMode || ev.target?.tagName === "INPUT") return;
    if (ev.key === "ArrowRight" && currentSlide < slidesData.length - 1) {
      currentSlide++;
      renderView();
      options.onRender?.();
    } else if (ev.key === "ArrowLeft" && currentSlide > 0) {
      currentSlide--;
      renderView();
      options.onRender?.();
    }
  };
  window.addEventListener("keydown", keyHandler);

  stageEl.innerHTML = "";
  stageEl.appendChild(container);
  renderView();

  function slideMatchesQuery(slide, qLower) {
    if (slide.notesText.toLowerCase().includes(qLower)) return true;
    for (const sh of slide.shapes) {
      if (sh.type === "text") {
        for (const p of sh.paragraphs) {
          if (p.runs.map((r) => r.text).join("").toLowerCase().includes(qLower)) return true;
        }
      } else if (sh.type === "table") {
        for (const row of sh.rows) {
          if (row.some((c) => c.toLowerCase().includes(qLower))) return true;
        }
      }
    }
    return false;
  }

  return {
    outline: slidesData.map((s, idx) => ({
      id: `pptx-slide-${s.index}`,
      level: 1,
      text: `${s.index}. ${s.title}`,
      onSelect: () => {
        currentSlide = idx;
        renderView();
        options.onRender?.();
        if (waterfallMode) {
          document.getElementById(`pptx-slide-${s.index}`)?.scrollIntoView({ behavior: "smooth" });
        }
      }
    })),
    searchRoot: container,
    beforeSearch: (q) => {
      const qLower = q.trim().toLowerCase();
      if (!qLower || waterfallMode) return;
      if (!slideMatchesQuery(slidesData[currentSlide], qLower)) {
        const hitIdx = slidesData.findIndex((s) => slideMatchesQuery(s, qLower));
        if (hitIdx >= 0) {
          currentSlide = hitIdx;
          renderView();
        }
      }
    },
    dispose: () => {
      window.removeEventListener("keydown", keyHandler);
      zip.dispose();
    }
  };
}
