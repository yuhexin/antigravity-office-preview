/**
 * High-fidelity OOXML Word (.docx) Parser & DOM Renderer
 * Supports headings + TOC anchors, run formatting, lists, merged tables,
 * cell shading, headers/footers, hyperlinks, and embedded media blobs.
 */

import { openZipArchive, resolveRelPath } from "../zip.js";

function qLocal(node, localName) {
  if (!node || !node.children) return null;
  for (const child of node.children) {
    if (child.localName === localName) return child;
  }
  return null;
}

function qAllLocal(node, localName) {
  const out = [];
  if (!node || !node.children) return out;
  for (const child of node.children) {
    if (child.localName === localName) out.push(child);
  }
  return out;
}

function attrVal(el, name) {
  if (!el || !el.attributes) return null;
  for (const a of el.attributes) {
    if (a.localName === name || a.name === name) return a.value;
  }
  return null;
}

export async function renderDocx(bytes, stageEl) {
  const zip = await openZipArchive(bytes);
  const docXml = await zip.readXml("word/document.xml");
  if (!docXml) {
    zip.dispose();
    throw new Error("Invalid .docx file: missing word/document.xml");
  }

  // Parse relationships (images & hyperlinks)
  const relsMap = new Map();
  const relsXml = await zip.readXml("word/_rels/document.xml.rels");
  if (relsXml) {
    for (const rel of relsXml.getElementsByTagName("Relationship")) {
      const id = rel.getAttribute("Id");
      const target = rel.getAttribute("Target");
      const mode = rel.getAttribute("TargetMode");
      if (id && target) {
        relsMap.set(id, { target, external: mode === "External" });
      }
    }
  }

  // Parse style map (styleId -> heading level / name)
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
      let headingLevel = 0;
      const hm = styleName.match(/^heading\s*([1-6])/i) || styleId?.match(/^Heading([1-6])/i) || styleName.match(/^标题\s*([1-6])/);
      if (hm) headingLevel = Number(hm[1]);
      else if (/^title$/i.test(styleName) || styleId === "Title") headingLevel = 1;
      else if (outlineLvlEl) {
        const lv = Number(attrVal(outlineLvlEl, "val"));
        if (!Number.isNaN(lv) && lv >= 0 && lv <= 5) headingLevel = lv + 1;
      }
      if (styleId) styleMap.set(styleId, { styleName, headingLevel });
    }
  }

  const outline = [];
  let headingCounter = 0;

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

      const colorEl = qLocal(rPr, "color");
      const colorVal = attrVal(colorEl, "val");
      if (colorVal && colorVal !== "auto" && /^[0-9a-fA-F]{6}$/.test(colorVal)) {
        span.style.color = `#${colorVal}`;
      }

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
        const blips = child.getElementsByTagName("*");
        for (const b of blips) {
          if (b.localName === "blip") {
            const embedId = attrVal(b, "embed");
            const rel = embedId ? relsMap.get(embedId) : null;
            if (rel && !rel.external) {
              const mediaPath = resolveRelPath("word/document.xml", rel.target);
              const blobUrl = await zip.readBlobUrl(mediaPath);
              if (blobUrl) {
                const img = document.createElement("img");
                img.src = blobUrl;
                img.className = "docx-img";
                img.alt = mediaPath.split("/").pop() || "Embedded image";
                span.appendChild(img);
              }
            }
          }
        }
      }
    }

    frag.appendChild(span);
    return frag;
  }

  async function renderParagraph(pEl) {
    const pPr = qLocal(pEl, "pPr");
    const pStyleEl = pPr ? qLocal(pPr, "pStyle") : null;
    const styleId = attrVal(pStyleEl, "val");
    const styleInfo = styleId ? styleMap.get(styleId) : null;
    const headingLvl = styleInfo?.headingLevel || 0;
    const isList = Boolean(pPr && qLocal(pPr, "numPr"));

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

    if (isList) {
      const bullet = document.createElement("span");
      bullet.textContent = "• ";
      bullet.style.fontWeight = "700";
      bullet.style.marginRight = "4px";
      el.style.paddingLeft = el.style.paddingLeft || "20px";
      el.appendChild(bullet);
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
        if (rel?.target) {
          a.href = rel.target;
          a.title = rel.target;
          a.addEventListener("click", (ev) => ev.preventDefault());
        }
        for (const sub of qAllLocal(child, "r")) {
          a.appendChild(await renderRun(sub));
        }
        el.appendChild(a);
      }
    }

    const plain = (el.textContent || "").trim();
    if (!plain && !el.querySelector("img")) {
      el.innerHTML = "&nbsp;";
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

    // Track vertical merge anchors per grid column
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

  // Optional header1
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

  const bodyEl = docXml.getElementsByTagName("*")[0]
    ? qLocal(docXml.documentElement, "body")
    : null;

  if (bodyEl) {
    for (const node of bodyEl.children) {
      if (node.localName === "p") {
        page.appendChild(await renderParagraph(node));
      } else if (node.localName === "tbl") {
        page.appendChild(await renderTable(node));
      }
    }
  }

  // Optional footer1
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
    dispose: () => zip.dispose()
  };
}
