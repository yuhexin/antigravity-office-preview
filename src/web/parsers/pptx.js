/**
 * OOXML Presentation (.pptx) Renderer
 * Supports both Single-Slide Deck Mode (with ←/→ keyboard navigation & Speaker Notes)
 * and Waterfall Storyboard Mode, preserving EMU geometry, colors, tables, and media.
 */

import { openZipArchive, resolveRelPath } from "../zip.js";

function findFirstLocal(root, localName) {
  if (!root) return null;
  for (const el of root.getElementsByTagName("*")) {
    if (el.localName === localName) return el;
  }
  return null;
}

export async function renderPptx(bytes, stageEl, options = {}) {
  const zip = await openZipArchive(bytes);
  const presXml = await zip.readXml("ppt/presentation.xml");
  let slideCx = 12192000; // Default 16:9 EMU width
  let slideCy = 6858000;

  if (presXml) {
    const sldSz = findFirstLocal(presXml, "sldSz");
    if (sldSz) {
      slideCx = Number(sldSz.getAttribute("cx") || slideCx);
      slideCy = Number(sldSz.getAttribute("cy") || slideCy);
    }
  }
  const aspectPct = Math.max(45, Math.min(80, (slideCy / slideCx) * 100));

  const slidePaths = zip
    .entries()
    .filter((k) => /^ppt\/slides\/slide\d+\.xml$/.test(k))
    .sort((a, b) => {
      const na = Number(a.match(/slide(\d+)\.xml/)[1]);
      const nb = Number(b.match(/slide(\d+)\.xml/)[1]);
      return na - nb;
    });

  const slidesData = [];

  for (let i = 0; i < slidePaths.length; i++) {
    const sPath = slidePaths[i];
    const sXml = await zip.readXml(sPath);
    if (!sXml) continue;

    // Slide relationships for images
    const relMap = new Map();
    const relPath = `ppt/slides/_rels/${sPath.split("/").pop()}.rels`;
    const rXml = await zip.readXml(relPath);
    if (rXml) {
      for (const rel of rXml.getElementsByTagName("Relationship")) {
        const id = rel.getAttribute("Id");
        const target = rel.getAttribute("Target");
        if (id && target) relMap.set(id, resolveRelPath(sPath, target));
      }
    }

    const shapes = [];
    let slideTitle = "";

    const spTree = findFirstLocal(sXml, "spTree");
    if (spTree) {
      for (const child of spTree.children) {
        const ln = child.localName;
        if (ln !== "sp" && ln !== "pic" && ln !== "graphicFrame") continue;

        const xfrm = findFirstLocal(child, "xfrm");
        const off = xfrm ? findFirstLocal(xfrm, "off") : null;
        const ext = xfrm ? findFirstLocal(xfrm, "ext") : null;

        const xPct = off ? (Number(off.getAttribute("x") || 0) / slideCx) * 100 : 6;
        const yPct = off ? (Number(off.getAttribute("y") || 0) / slideCy) * 100 : 8 + shapes.length * 16;
        const wPct = ext ? (Number(ext.getAttribute("cx") || 0) / slideCx) * 100 : 88;
        const hPct = ext ? (Number(ext.getAttribute("cy") || 0) / slideCy) * 100 : 18;

        const ph = findFirstLocal(child, "ph");
        const phType = ph ? ph.getAttribute("type") || "" : "";
        const isTitle = phType === "title" || phType === "ctrTitle";

        if (ln === "pic") {
          const blip = findFirstLocal(child, "blip");
          let embedId = null;
          if (blip) {
            for (const a of blip.attributes) {
              if (a.localName === "embed") embedId = a.value;
            }
          }
          const mediaTarget = embedId ? relMap.get(embedId) : null;
          const imgUrl = mediaTarget ? await zip.readBlobUrl(mediaTarget) : null;
          if (imgUrl) {
            shapes.push({ type: "image", xPct, yPct, wPct, hPct, imgUrl });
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

        // Text shape (`sp`)
        const paragraphs = [];
        const txBody = findFirstLocal(child, "txBody");
        if (txBody) {
          for (const p of txBody.children) {
            if (p.localName !== "p") continue;
            const pPr = findFirstLocal(p, "pPr");
            const lvl = Number(pPr?.getAttribute("lvl") || 0);
            const algn = pPr?.getAttribute("algn") || "";
            const hasBullet = Boolean(pPr && (findFirstLocal(pPr, "buChar") || findFirstLocal(pPr, "buAutoNum")));

            const runs = [];
            for (const r of p.children) {
              if (r.localName !== "r") continue;
              const rPr = findFirstLocal(r, "rPr");
              const tEl = findFirstLocal(r, "t");
              const txt = tEl?.textContent || "";
              if (!txt) continue;

              let hexColor = "";
              const srgb = rPr ? findFirstLocal(rPr, "srgbClr") : null;
              if (srgb?.getAttribute("val")) hexColor = `#${srgb.getAttribute("val")}`;

              const szHundredths = Number(rPr?.getAttribute("sz") || 0);
              runs.push({
                text: txt,
                bold: rPr?.getAttribute("b") === "1" || isTitle,
                italic: rPr?.getAttribute("i") === "1",
                fontSizePx: szHundredths > 0 ? Math.round((szHundredths / 100) * 0.95) : isTitle ? 24 : 14,
                color: hexColor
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

    // Speaker notes
    let notesText = "";
    const notesXml = await zip.readXml(`ppt/notesSlides/notesSlide${i + 1}.xml`);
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
    };
    nav.appendChild(modeBtn);
    container.appendChild(nav);
  }

  const keyHandler = (ev) => {
    if (waterfallMode || ev.target?.tagName === "INPUT") return;
    if (ev.key === "ArrowRight" && currentSlide < slidesData.length - 1) {
      currentSlide++;
      renderView();
    } else if (ev.key === "ArrowLeft" && currentSlide > 0) {
      currentSlide--;
      renderView();
    }
  };
  window.addEventListener("keydown", keyHandler);

  stageEl.innerHTML = "";
  stageEl.appendChild(container);
  renderView();

  return {
    outline: slidesData.map((s, idx) => ({
      id: `pptx-slide-${s.index}`,
      level: 1,
      text: `${s.index}. ${s.title}`,
      onSelect: () => {
        currentSlide = idx;
        renderView();
        if (waterfallMode) {
          document.getElementById(`pptx-slide-${s.index}`)?.scrollIntoView({ behavior: "smooth" });
        }
      }
    })),
    dispose: () => {
      window.removeEventListener("keydown", keyHandler);
      zip.dispose();
    }
  };
}
