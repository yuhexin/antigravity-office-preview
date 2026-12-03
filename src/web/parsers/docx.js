/**
 * OOXML Word (.docx) Parser & DOM Renderer
 * Supports headings + TOC anchors, numbering.xml ordered/bullet lists,
 * theme1.xml colors, run formatting, merged tables, textboxes, headers/footers,
 * hyperlinks via host openLink, and embedded media blobs.
 */

import {
  openZipArchive,
  resolveRelPath,
  parseRelsXml,
  parseThemeColorScheme,
  qLocal,
  qAllLocal,
  attrVal
} from "../zip.js";

function toRoman(num) {
  const map = [
    [1000, "M"], [900, "CM"], [500, "D"], [400, "CD"],
    [100, "C"], [90, "XC"], [50, "L"], [40, "XL"],
    [10, "X"], [9, "IX"], [5, "V"], [4, "IV"], [1, "I"]
  ];
  let n = Math.max(1, num);
  let out = "";
  for (const [val, sym] of map) {
    while (n >= val) {
      out += sym;
      n -= val;
    }
  }
  return out;
}

function toAlpha(num) {
  let n = Math.max(1, num);
  let out = "";
  while (n > 0) {
    const rem = (n - 1) % 26;
    out = String.fromCharCode(97 + rem) + out;
    n = Math.floor((n - 1) / 26);
  }
  return out;
}

function formatNumberMarker(numFmt, count, lvlText = "%1.") {
  if (numFmt === "bullet" || !numFmt) return "• ";
  let formatted = String(count);
  if (numFmt === "lowerLetter") formatted = toAlpha(count);
  else if (numFmt === "upperLetter") formatted = toAlpha(count).toUpperCase();
  else if (numFmt === "lowerRoman") formatted = toRoman(count).toLowerCase();
  else if (numFmt === "upperRoman") formatted = toRoman(count);

  if (lvlText && /%\d+/.test(lvlText)) {
    return `${lvlText.replace(/%\d+/g, formatted)} `;
  }
  return `${formatted}. `;
}

function parseNumbering(numberingXml) {
  const abstractMap = new Map();
  const numMap = new Map();
  if (!numberingXml) return { abstractMap, numMap };

  for (const node of numberingXml.getElementsByTagName("*")) {
    if (node.localName === "abstractNum") {
      const absId = attrVal(node, "abstractNumId");
      if (!absId) continue;
      const levels = new Map();
      for (const lvlEl of qAllLocal(node, "lvl")) {
        const ilvl = Number(attrVal(lvlEl, "ilvl") || 0);
        const startEl = qLocal(lvlEl, "start");
        const numFmtEl = qLocal(lvlEl, "numFmt");
        const lvlTextEl = qLocal(lvlEl, "lvlText");
        levels.set(ilvl, {
          start: Number(attrVal(startEl, "val") || 1),
          numFmt: attrVal(numFmtEl, "val") || "bullet",
          lvlText: attrVal(lvlTextEl, "val") || "%1."
        });
      }
      abstractMap.set(absId, levels);
    } else if (node.localName === "num") {
      const numId = attrVal(node, "numId");
      const absEl = qLocal(node, "abstractNumId");
      const absId = attrVal(absEl, "val");
      if (numId && absId) {
        numMap.set(numId, absId);
      }
    }
  }
  return { abstractMap, numMap };
}

export async function renderDocx(bytes, stageEl, options = {}) {
  const zip = await openZipArchive(bytes);
  const docXml = await zip.readXml("word/document.xml");
  if (!docXml) {
    zip.dispose();
    throw new Error("Invalid .docx file: missing word/document.xml");
  }

  const relsMap = parseRelsXml(
    await zip.readXml("word/_rels/document.xml.rels"),
    "word/document.xml"
  );
  const themeColors = parseThemeColorScheme(await zip.readXml("word/theme/theme1.xml"));
  const numbering = parseNumbering(await zip.readXml("word/numbering.xml"));
  const listCounters = new Map();

  // Parse style map (styleId -> heading level / name / numPr)
  const styleMap = new Map();
  const stylesXml = await zip.readXml("word/styles.xml");
  if (stylesXml) {
    for (const st of stylesXml.getElementsByTagName("*")) {
      if (st.localName !== "style") continue;
      const styleId = attrVal(st, "styleId");
      const nameEl = qLocal(st, "name");
      const styleName = attrVal(nameEl, "val") || styleId || "";
      const pPr = qLocal(st, "pPr");
      const outlineLvlEl = pPr ? qLocal(pPr, "outlineLvl") : null;
      const styleNumPr = pPr ? qLocal(pPr, "numPr") : null;
      let headingLevel = 0;
      const hm =
        styleName.match(/^heading\s*([1-6])/i) ||
        styleId?.match(/^Heading([1-6])/i) ||
        styleName.match(/^标题\s*([1-6])/);
      if (hm) headingLevel = Number(hm[1]);
      else if (/^title$/i.test(styleName) || styleId === "Title") headingLevel = 1;
      else if (outlineLvlEl) {
        const lv = Number(attrVal(outlineLvlEl, "val"));
        if (!Number.isNaN(lv) && lv >= 0 && lv <= 5) headingLevel = lv + 1;
      }
      if (styleId) {
        styleMap.set(styleId, { styleName, headingLevel, numPr: styleNumPr });
      }
    }
  }

  const outline = [];
  let headingCounter = 0;

  function resolveColorVal(colorEl) {
    if (!colorEl) return "";
    const val = attrVal(colorEl, "val");
    if (val && val !== "auto" && /^[0-9a-fA-F]{6}$/.test(val)) {
      return `#${val}`;
    }
    const themeColor = attrVal(colorEl, "themeColor");
    if (themeColor && themeColors.has(themeColor)) {
      return themeColors.get(themeColor);
    }
    return "";
  }

  function nextListMarker(numPr) {
    const ilvlEl = qLocal(numPr, "ilvl");
    const numIdEl = qLocal(numPr, "numId");
    const ilvl = Number(attrVal(ilvlEl, "val") || 0);
    const numId = attrVal(numIdEl, "val");
    if (!numId || numId === "0") return null;

    const absId = numbering.numMap.get(numId);
    const lvlDef = absId ? numbering.abstractMap.get(absId)?.get(ilvl) : null;
    if (!lvlDef || lvlDef.numFmt === "bullet") {
      return { ilvl, text: "• " };
    }

    const key = `${numId}:${ilvl}`;
    const prev = listCounters.get(key);
    const nextVal = prev === undefined ? lvlDef.start : prev + 1;
    listCounters.set(key, nextVal);
    // Reset deeper levels for this numId
    for (const k of listCounters.keys()) {
      if (k.startsWith(`${numId}:`)) {
        const lvlNum = Number(k.split(":")[1]);
        if (lvlNum > ilvl) listCounters.delete(k);
      }
    }
    return {
      ilvl,
      text: formatNumberMarker(lvlDef.numFmt, nextVal, lvlDef.lvlText)
    };
  }

  async function renderRun(rEl) {
    const frag = document.createDocumentFragment();
    const rPr = qLocal(rEl, "rPr");
    const span = document.createElement("span");

    if (rPr) {
      if (qLocal(rPr, "b")) span.style.fontWeight = "700";
      if (qLocal(rPr, "i")) span.style.fontStyle = "italic";
      const uEl = qLocal(rPr, "u");
      const strikeEl = qLocal(rPr, "strike");
      const decos = [];
      if (uEl && attrVal(uEl, "val") !== "none") decos.push("underline");
      if (strikeEl) decos.push("line-through");
      if (decos.length) span.style.textDecoration = decos.join(" ");

      const resolvedColor = resolveColorVal(qLocal(rPr, "color"));
      if (resolvedColor) span.style.color = resolvedColor;

      const hlEl = qLocal(rPr, "highlight");
      const hlVal = attrVal(hlEl, "val");
      if (hlVal && hlVal !== "none") {
        span.style.backgroundColor = hlVal === "yellow" ? "#fef08a" : hlVal;
        span.style.color = "#0f172a";
      }

      const szEl = qLocal(rPr, "sz");
      const halfPts = Number(attrVal(szEl, "val"));
      if (halfPts && halfPts > 0) {
        span.style.fontSize = `${Math.max(9, Math.min(42, halfPts / 2))}pt`;
      }

      const vaEl = qLocal(rPr, "vertAlign");
      const va = attrVal(vaEl, "val");
      if (va === "superscript") {
        span.style.verticalAlign = "super";
        span.style.fontSize = "0.8em";
      } else if (va === "subscript") {
        span.style.verticalAlign = "sub";
        span.style.fontSize = "0.8em";
      }
    }

    for (const child of rEl.children) {
      const ln = child.localName;
      if (ln === "t") {
        span.appendChild(document.createTextNode(child.textContent || ""));
      } else if (ln === "tab") {
        span.appendChild(document.createTextNode("\u00a0\u00a0\u00a0\u00a0"));
      } else if (ln === "br") {
        span.appendChild(document.createElement("br"));
      } else if (ln === "drawing" || ln === "pict") {
        const seenTextboxes = new Set();
        const UNSUPPORTED_IMG_RE = /\.(emf|wmf|tiff?)$/i;
        for (const node of child.getElementsByTagName("*")) {
          if (node.localName === "blip" || node.localName === "imagedata") {
            const embedId =
              node.localName === "blip"
                ? attrVal(node, "embed")
                : attrVal(node, "id") || attrVal(node, "relid");
            const rel = embedId ? relsMap.get(embedId) : null;
            if (rel && !rel.external) {
              const mediaPath = rel.target.startsWith("word/")
                ? rel.target
                : resolveRelPath("word/document.xml", rel.target);
              const mediaName = mediaPath.split("/").pop() || "image";
              if (UNSUPPORTED_IMG_RE.test(mediaName)) {
                const badge = document.createElement("span");
                badge.className = "docx-vector-badge";
                badge.textContent = `[Embedded vector graphic: ${mediaName}]`;
                span.appendChild(badge);
                continue;
              }
              const blobUrl = await zip.readBlobUrl(mediaPath);
              if (blobUrl) {
                const img = document.createElement("img");
                img.src = blobUrl;
                img.className = "docx-img";
                img.alt = mediaName;
                span.appendChild(img);
              }
            }
          } else if (node.localName === "txbxContent") {
            // Avoid double-rendering mc:Fallback inside mc:AlternateContent in XML DOM
            let inFallback = false;
            for (let anc = node.parentElement; anc; anc = anc.parentElement) {
              if (anc.localName === "Fallback") {
                inFallback = true;
                break;
              }
            }
            if (inFallback || seenTextboxes.has(node)) continue;
            seenTextboxes.add(node);
            const box = document.createElement("div");
            box.className = "docx-textbox";
            for (const sub of node.children) {
              if (sub.localName === "p") {
                box.appendChild(await renderParagraph(sub));
              } else if (sub.localName === "tbl") {
                box.appendChild(await renderTable(sub));
              }
            }
            if (box.textContent?.trim() || box.querySelector("img")) {
              frag.appendChild(box);
            }
          }
        }
      }
    }

    if (span.childNodes.length > 0) {
      frag.appendChild(span);
    }
    return frag;
  }

  async function renderParagraph(pEl) {
    const pPr = qLocal(pEl, "pPr");
    const pStyleEl = pPr ? qLocal(pPr, "pStyle") : null;
    const styleId = attrVal(pStyleEl, "val");
    const styleInfo = styleId ? styleMap.get(styleId) : null;
    const headingLvl = styleInfo?.headingLevel || 0;
    const numPr = (pPr ? qLocal(pPr, "numPr") : null) || styleInfo?.numPr || null;

    const tag = headingLvl >= 1 && headingLvl <= 4 ? `h${headingLvl}` : "p";
    const el = document.createElement(tag);

    if (pPr) {
      const jcEl = qLocal(pPr, "jc");
      const jc = attrVal(jcEl, "val");
      if (jc === "center" || jc === "right") el.style.textAlign = jc;
      else if (jc === "both" || jc === "distribute") el.style.textAlign = "justify";

      const indEl = qLocal(pPr, "ind");
      const leftTwips = Number(attrVal(indEl, "left"));
      if (leftTwips > 0) {
        el.style.paddingLeft = `${Math.min(180, Math.round(leftTwips / 20))}px`;
      }

      const shdEl = qLocal(pPr, "shd");
      const fill = attrVal(shdEl, "fill");
      if (fill && fill !== "auto" && /^[0-9a-fA-F]{6}$/.test(fill)) {
        el.style.backgroundColor = `#${fill}`;
        el.style.padding = "6px 10px";
        el.style.borderRadius = "4px";
      }
    }

    if (numPr) {
      const marker = nextListMarker(numPr);
      if (marker) {
        const markerSpan = document.createElement("span");
        markerSpan.textContent = marker.text;
        markerSpan.style.fontWeight = "700";
        markerSpan.style.marginRight = "4px";
        if (!el.style.paddingLeft) {
          el.style.paddingLeft = `${20 + marker.ilvl * 18}px`;
        }
        el.appendChild(markerSpan);
      }
    }

    for (const child of pEl.children) {
      if (child.localName === "r") {
        el.appendChild(await renderRun(child));
      } else if (child.localName === "hyperlink") {
        const rId = attrVal(child, "id");
        const rel = rId ? relsMap.get(rId) : null;
        const a = document.createElement("a");
        a.style.color = "var(--accent)";
        a.style.textDecoration = "underline";
        a.style.cursor = "pointer";
        if (rel?.target && /^https?:\/\/|^mailto:/i.test(rel.target)) {
          a.href = rel.target;
          a.title = rel.target;
          a.addEventListener("click", (ev) => {
            ev.preventDefault();
            options.onOpenLink?.(rel.target);
          });
        }
        for (const sub of qAllLocal(child, "r")) {
          a.appendChild(await renderRun(sub));
        }
        el.appendChild(a);
      }
    }

    const plain = (el.textContent || "").trim();
    if (!plain && !el.querySelector("img")) {
      el.appendChild(document.createTextNode("\u00a0"));
    } else if (headingLvl >= 1 && headingLvl <= 4 && plain) {
      const id = `docx-h-${++headingCounter}`;
      el.id = id;
      outline.push({ id, level: headingLvl, text: plain });
    }

    return el;
  }

  async function renderTable(tblEl) {
    const table = document.createElement("table");
    table.className = "docx-table";
    const rows = qAllLocal(tblEl, "tr");
    const activeVMerge = new Map();

    for (let rIdx = 0; rIdx < rows.length; rIdx++) {
      const tr = document.createElement("tr");
      const cells = qAllLocal(rows[rIdx], "tc");
      let colCursor = 0;

      for (const tc of cells) {
        const tcPr = qLocal(tc, "tcPr");
        const gridSpanEl = tcPr ? qLocal(tcPr, "gridSpan") : null;
        const span = Math.max(1, Number(attrVal(gridSpanEl, "val") || 1));
        const vMergeEl = tcPr ? qLocal(tcPr, "vMerge") : null;

        if (vMergeEl) {
          const vmVal = attrVal(vMergeEl, "val");
          if (vmVal !== "restart" && activeVMerge.has(colCursor)) {
            const anchorTd = activeVMerge.get(colCursor);
            anchorTd.rowSpan = (anchorTd.rowSpan || 1) + 1;
            colCursor += span;
            continue;
          }
        }

        const td = document.createElement(rIdx === 0 ? "th" : "td");
        if (span > 1) td.colSpan = span;

        if (tcPr) {
          const shd = qLocal(tcPr, "shd");
          const fill = attrVal(shd, "fill");
          if (fill && fill !== "auto" && /^[0-9a-fA-F]{6}$/.test(fill)) {
            td.style.backgroundColor = `#${fill}`;
          }
        }

        if (vMergeEl && (attrVal(vMergeEl, "val") || "restart") === "restart") {
          activeVMerge.set(colCursor, td);
        } else {
          activeVMerge.delete(colCursor);
        }

        for (const child of tc.children) {
          if (child.localName === "p") {
            td.appendChild(await renderParagraph(child));
          } else if (child.localName === "tbl") {
            td.appendChild(await renderTable(child));
          }
        }

        tr.appendChild(td);
        colCursor += span;
      }
      table.appendChild(tr);
    }
    return table;
  }

  const wrapper = document.createElement("div");
  wrapper.className = "docx-container";
  const page = document.createElement("article");
  page.className = "docx-page";

  const headerXml = await zip.readXml("word/header1.xml");
  if (headerXml) {
    const hdrText = (headerXml.documentElement?.textContent || "").trim();
    if (hdrText) {
      const hdr = document.createElement("div");
      hdr.className = "docx-header";
      hdr.textContent = hdrText;
      page.appendChild(hdr);
    }
  }

  const bodyEl = docXml.documentElement ? qLocal(docXml.documentElement, "body") : null;
  if (bodyEl) {
    for (const node of bodyEl.children) {
      if (node.localName === "p") {
        page.appendChild(await renderParagraph(node));
      } else if (node.localName === "tbl") {
        page.appendChild(await renderTable(node));
      }
    }
  }

  const footerXml = await zip.readXml("word/footer1.xml");
  if (footerXml) {
    const ftrText = (footerXml.documentElement?.textContent || "").trim();
    if (ftrText) {
      const ftr = document.createElement("div");
      ftr.className = "docx-footer";
      ftr.textContent = ftrText;
      page.appendChild(ftr);
    }
  }

  wrapper.appendChild(page);
  stageEl.innerHTML = "";
  stageEl.appendChild(wrapper);

  return {
    outline,
    searchRoot: page,
    dispose: () => zip.dispose()
  };
}
