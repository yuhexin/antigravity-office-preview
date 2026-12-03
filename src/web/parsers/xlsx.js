/**
 * Interactive OOXML Spreadsheet (.xlsx) & Delimited (.csv/.tsv) Renderer
 * Features multi-sheet tabs, merged cells (<mergeCells>), Excel serial dates,
 * sticky headers, live row filter with text highlight, numeric stats,
 * cell-range Markdown selection, and inline CSV editing/saving via host write.
 */

import { openZipArchive, parseRelsXml } from "../zip.js";

function colLettersToIndex(letters) {
  let col = 0;
  for (let i = 0; i < letters.length; i++) {
    col = col * 26 + (letters.toUpperCase().charCodeAt(i) - 64);
  }
  return col - 1;
}

export function indexToColLetters(index) {
  let n = index + 1;
  let s = "";
  while (n > 0) {
    const rem = (n - 1) % 26;
    s = String.fromCharCode(65 + rem) + s;
    n = Math.floor((n - 1) / 26);
  }
  return s;
}

function parseCellRef(ref) {
  const m = /^([A-Za-z]+)(\d+)$/.exec(ref || "");
  if (!m) return { r: 0, c: 0 };
  return { c: colLettersToIndex(m[1]), r: Number(m[2]) - 1 };
}

function parseMergeRange(ref) {
  const parts = String(ref || "").split(":");
  if (parts.length !== 2) return null;
  const a = parseCellRef(parts[0]);
  const b = parseCellRef(parts[1]);
  return {
    r1: Math.min(a.r, b.r),
    c1: Math.min(a.c, b.c),
    r2: Math.max(a.r, b.r),
    c2: Math.max(a.c, b.c)
  };
}

function formatExcelDateSerial(serial) {
  const utcDays = Math.floor(serial - 25569);
  const ms = utcDays * 86400 * 1000;
  const d = new Date(ms);
  if (Number.isNaN(d.getTime())) return String(serial);
  return d.toISOString().slice(0, 10);
}

function isDateNumFmt(numFmtId, code = "") {
  if ((numFmtId >= 14 && numFmtId <= 22) || (numFmtId >= 45 && numFmtId <= 47)) {
    return true;
  }
  if (!code) return false;
  const cleaned = code.replace(/"[^"]*"/g, "").replace(/\[[^\]]*\]/g, "");
  return /[ymdhs]/i.test(cleaned) && !/[#0]/.test(cleaned);
}

export function parseDelimitedText(text, delimiter = ",") {
  const rows = [];
  let row = [];
  let field = "";
  let inQuotes = false;

  for (let i = 0; i < text.length; i++) {
    const ch = text[i];
    if (inQuotes) {
      if (ch === '"') {
        if (text[i + 1] === '"') {
          field += '"';
          i++;
        } else {
          inQuotes = false;
        }
      } else {
        field += ch;
      }
    } else if (ch === '"') {
      inQuotes = true;
    } else if (ch === delimiter) {
      row.push(field);
      field = "";
    } else if (ch === "\n") {
      row.push(field);
      rows.push(row);
      row = [];
      field = "";
    } else if (ch !== "\r") {
      field += ch;
    }
  }
  if (field.length > 0 || row.length > 0) {
    row.push(field);
    rows.push(row);
  }
  return rows;
}

export function serializeDelimitedRows(rows, delimiter = ",") {
  return rows
    .map((row) =>
      row
        .map((cell) => {
          const s = String(cell ?? "");
          if (s.includes(delimiter) || s.includes('"') || s.includes("\n") || s.includes("\r")) {
            return `"${s.replace(/"/g, '""')}"`;
          }
          return s;
        })
        .join(delimiter)
    )
    .join("\n");
}

function appendHighlightedText(td, text, queryLower) {
  if (!queryLower) {
    td.textContent = text;
    return;
  }
  const lower = text.toLowerCase();
  let start = 0;
  let pos = lower.indexOf(queryLower, start);
  if (pos < 0) {
    td.textContent = text;
    return;
  }
  while (pos >= 0) {
    if (pos > start) {
      td.appendChild(document.createTextNode(text.slice(start, pos)));
    }
    const mark = document.createElement("mark");
    mark.className = "hl";
    mark.textContent = text.slice(pos, pos + queryLower.length);
    td.appendChild(mark);
    start = pos + queryLower.length;
    pos = lower.indexOf(queryLower, start);
  }
  if (start < text.length) {
    td.appendChild(document.createTextNode(text.slice(start)));
  }
}

async function parseXlsxWorkbook(bytes) {
  const zip = await openZipArchive(bytes);
  try {
    const sharedStrings = [];
    const ssXml = await zip.readXml("xl/sharedStrings.xml");
    if (ssXml) {
      for (const si of ssXml.getElementsByTagName("*")) {
        if (si.localName !== "si") continue;
        const parts = [];
        for (const node of si.getElementsByTagName("*")) {
          if (node.localName === "t") parts.push(node.textContent || "");
        }
        sharedStrings.push(parts.join(""));
      }
    }

    const customFmts = new Map();
    const xfDateFlags = [];
    const stylesXml = await zip.readXml("xl/styles.xml");
    if (stylesXml) {
      for (const nf of stylesXml.getElementsByTagName("*")) {
        if (nf.localName === "numFmt") {
          const id = Number(nf.getAttribute("numFmtId"));
          const code = nf.getAttribute("formatCode") || "";
          customFmts.set(id, code);
        }
      }
      for (const cellXfs of stylesXml.getElementsByTagName("*")) {
        if (cellXfs.localName === "cellXfs") {
          for (const xf of cellXfs.children) {
            if (xf.localName !== "xf") continue;
            const nfId = Number(xf.getAttribute("numFmtId") || 0);
            xfDateFlags.push(isDateNumFmt(nfId, customFmts.get(nfId)));
          }
        }
      }
    }

    const relMap = parseRelsXml(
      await zip.readXml("xl/_rels/workbook.xml.rels"),
      "xl/workbook.xml"
    );

    const wbXml = await zip.readXml("xl/workbook.xml");
    const sheets = [];
    if (wbXml) {
      let fallbackIdx = 1;
      for (const sh of wbXml.getElementsByTagName("*")) {
        if (sh.localName !== "sheet") continue;
        const name = sh.getAttribute("name") || `Sheet${fallbackIdx}`;
        let rId = null;
        for (const a of sh.attributes) {
          if (a.localName === "id") rId = a.value;
        }
        const sheetPath =
          (rId && relMap.get(rId)?.target) || `xl/worksheets/sheet${fallbackIdx}.xml`;
        fallbackIdx++;

        const wsXml = await zip.readXml(sheetPath);
        if (!wsXml) continue;

        const grid = [];
        let maxCol = 0;

        for (const rowEl of wsXml.getElementsByTagName("*")) {
          if (rowEl.localName !== "row") continue;
          const rNum = Number(rowEl.getAttribute("r") || grid.length + 1) - 1;
          while (grid.length <= rNum) grid.push([]);
          const rowArr = grid[rNum];

          let nextCol = 0;
          for (const cEl of rowEl.children) {
            if (cEl.localName !== "c") continue;
            const ref = cEl.getAttribute("r");
            const cIdx = ref ? parseCellRef(ref).c : nextCol;
            nextCol = cIdx + 1;
            if (cIdx + 1 > maxCol) maxCol = cIdx + 1;

            const cType = cEl.getAttribute("t") || "";
            const styleIdx = Number(cEl.getAttribute("s") || -1);
            let val = "";

            if (cType === "inlineStr") {
              const parts = [];
              for (const tNode of cEl.getElementsByTagName("*")) {
                if (tNode.localName === "t") parts.push(tNode.textContent || "");
              }
              val = parts.join("");
            } else {
              let vText = "";
              for (const sub of cEl.children) {
                if (sub.localName === "v") vText = sub.textContent || "";
              }
              if (cType === "s") {
                val = sharedStrings[Number(vText)] ?? vText;
              } else if (cType === "b") {
                val = vText === "1" ? "TRUE" : "FALSE";
              } else if (cType === "str" || cType === "e") {
                val = vText;
              } else if (vText !== "") {
                const num = Number(vText);
                if (!Number.isNaN(num) && styleIdx >= 0 && xfDateFlags[styleIdx]) {
                  val = formatExcelDateSerial(num);
                } else if (!Number.isNaN(num) && String(num) !== vText && /\.\d{7,}/.test(vText)) {
                  val = String(Number(num.toFixed(6)));
                } else {
                  val = vText;
                }
              }
            }
            rowArr[cIdx] = val;
          }
        }

        const merges = [];
        for (const mc of wsXml.getElementsByTagName("*")) {
          if (mc.localName !== "mergeCell") continue;
          const m = parseMergeRange(mc.getAttribute("ref"));
          if (m && (m.r2 > m.r1 || m.c2 > m.c1)) {
            merges.push(m);
            maxCol = Math.max(maxCol, m.c2 + 1);
            while (grid.length <= m.r2) grid.push([]);
          }
        }

        for (const r of grid) {
          for (let c = 0; c < maxCol; c++) {
            if (r[c] === undefined) r[c] = "";
          }
        }
        sheets.push({ name, rows: grid, colCount: maxCol, merges });
      }
    }
    return sheets;
  } finally {
    zip.dispose();
  }
}

export async function renderSpreadsheet(bytes, format, filename, stageEl, options = {}) {
  const delimiter = filename.toLowerCase().endsWith(".tsv") ? "\t" : ",";
  let sheets = [];
  if (format === "csv") {
    const text = new TextDecoder("utf-8").decode(bytes).replace(/^\uFEFF/, "");
    const rows = parseDelimitedText(text, delimiter);
    const colCount = rows.reduce((m, r) => Math.max(m, r.length), 0);
    for (const r of rows) {
      while (r.length < colCount) r.push("");
    }
    sheets = [{ name: filename, rows, colCount, merges: [] }];
  } else {
    sheets = await parseXlsxWorkbook(bytes);
  }

  if (!sheets.length) {
    sheets = [{ name: "Sheet1", rows: [], colCount: 0, merges: [] }];
  }

  let activeIdx = 0;
  if (options.initialSheet) {
    const found = sheets.findIndex((s) => s.name === options.initialSheet);
    if (found >= 0) activeIdx = found;
  }

  let anchorCell = null;
  let focusCell = null;
  let filterQuery = "";
  let dirtyCsv = false;

  const wrapper = document.createElement("div");
  wrapper.className = "xlsx-wrapper";

  const scrollArea = document.createElement("div");
  scrollArea.className = "xlsx-grid-scroll";

  const footer = document.createElement("div");
  footer.className = "xlsx-footer";

  const tabsEl = document.createElement("div");
  tabsEl.className = "sheet-tabs";

  const footerRight = document.createElement("div");
  footerRight.className = "xlsx-footer-right";

  const statsEl = document.createElement("div");
  statsEl.className = "xlsx-stats";

  const saveCsvBtn = document.createElement("button");
  saveCsvBtn.className = "btn btn-primary";
  saveCsvBtn.style.display = "none";
  saveCsvBtn.textContent = "Save Changes";
  saveCsvBtn.onclick = async () => {
    if (!options.onSaveCsv) return;
    saveCsvBtn.disabled = true;
    try {
      const content = serializeDelimitedRows(sheets[0].rows, delimiter);
      await options.onSaveCsv(content);
      dirtyCsv = false;
      saveCsvBtn.style.display = "none";
    } finally {
      saveCsvBtn.disabled = false;
    }
  };

  footerRight.appendChild(statsEl);
  footerRight.appendChild(saveCsvBtn);
  footer.appendChild(tabsEl);
  footer.appendChild(footerRight);
  wrapper.appendChild(scrollArea);
  wrapper.appendChild(footer);

  function computeRange() {
    if (!anchorCell || !focusCell) return null;
    return {
      r1: Math.min(anchorCell.r, focusCell.r),
      r2: Math.max(anchorCell.r, focusCell.r),
      c1: Math.min(anchorCell.c, focusCell.c),
      c2: Math.max(anchorCell.c, focusCell.c)
    };
  }

  function emitRangeSelection() {
    const range = computeRange();
    const sh = sheets[activeIdx];
    if (!range || !sh) {
      options.onSelectionChange?.(null);
      return;
    }
    const mdLines = [];
    const nums = [];
    for (let r = range.r1; r <= range.r2; r++) {
      const cells = [];
      for (let c = range.c1; c <= range.c2; c++) {
        const v = String(sh.rows[r]?.[c] ?? "")
          .replace(/\|/g, "\\|")
          .replace(/\r?\n/g, " ");
        cells.push(v);
        const n = Number(v);
        if (v !== "" && !Number.isNaN(n)) nums.push(n);
      }
      mdLines.push(`| ${cells.join(" | ")} |`);
      if (r === range.r1) {
        mdLines.push(`| ${cells.map(() => "---").join(" | ")} |`);
      }
    }

    const refLabel = `${sh.name}!${indexToColLetters(range.c1)}${range.r1 + 1}:${indexToColLetters(range.c2)}${range.r2 + 1}`;
    if (nums.length > 0) {
      const sum = nums.reduce((a, b) => a + b, 0);
      const avg = sum / nums.length;
      statsEl.textContent = `${refLabel}  |  Count: ${nums.length}  Sum: ${Number(sum.toFixed(4))}  Avg: ${Number(avg.toFixed(4))}`;
    } else {
      statsEl.textContent = `${refLabel}  |  Selected ${(range.r2 - range.r1 + 1) * (range.c2 - range.c1 + 1)} cell(s)`;
    }

    options.onSelectionChange?.({
      label: refLabel,
      markdown: `### Selected Range \`${refLabel}\` (${filename})\n\n${mdLines.join("\n")}`
    });
  }

  function buildMergeMaps(merges) {
    const anchors = new Map();
    const covered = new Set();
    for (const m of merges || []) {
      anchors.set(`${m.r1}:${m.c1}`, {
        rowSpan: m.r2 - m.r1 + 1,
        colSpan: m.c2 - m.c1 + 1
      });
      for (let r = m.r1; r <= m.r2; r++) {
        for (let c = m.c1; c <= m.c2; c++) {
          if (r !== m.r1 || c !== m.c1) covered.add(`${r}:${c}`);
        }
      }
    }
    return { anchors, covered };
  }

  function startCellEdit(td, r, c) {
    const sh = sheets[activeIdx];
    const currentVal = String(sh.rows[r]?.[c] ?? "");
    td.classList.add("editing-cell");
    td.textContent = "";
    const input = document.createElement("input");
    input.className = "cell-editor";
    input.value = currentVal;
    td.appendChild(input);
    input.focus();
    input.select();

    let committed = false;
    const finish = (save) => {
      if (committed) return;
      committed = true;
      if (save && input.value !== currentVal) {
        sh.rows[r][c] = input.value;
        dirtyCsv = true;
        saveCsvBtn.style.display = "inline-flex";
      }
      renderActiveSheet();
      if (anchorCell) emitRangeSelection();
    };

    input.addEventListener("keydown", (ev) => {
      if (ev.key === "Enter") {
        ev.preventDefault();
        finish(true);
      } else if (ev.key === "Escape") {
        ev.preventDefault();
        finish(false);
      }
    });
    input.addEventListener("blur", () => finish(true));
  }

  function renderActiveSheet() {
    const sh = sheets[activeIdx];
    const maxRenderRows = 1500;
    const cols = Math.max(1, sh.colCount);
    const q = filterQuery.trim().toLowerCase();
    const canEditCsv = format === "csv" && Boolean(options.canWrite);
    const mergeMaps = !q ? buildMergeMaps(sh.merges) : { anchors: new Map(), covered: new Set() };

    const table = document.createElement("table");
    table.className = "xlsx-table";

    const thead = document.createElement("thead");
    const hr = document.createElement("tr");
    const corner = document.createElement("th");
    corner.className = "corner-hdr";
    corner.textContent = "#";
    hr.appendChild(corner);

    for (let c = 0; c < cols; c++) {
      const th = document.createElement("th");
      th.textContent = indexToColLetters(c);
      hr.appendChild(th);
    }
    thead.appendChild(hr);
    table.appendChild(thead);

    const tbody = document.createElement("tbody");
    const range = computeRange();
    let shownRows = 0;
    let matchCount = 0;

    for (let r = 0; r < sh.rows.length && shownRows < maxRenderRows; r++) {
      const rowData = sh.rows[r] || [];
      if (q && r > 0) {
        const hit = rowData.some((cell) => String(cell ?? "").toLowerCase().includes(q));
        if (!hit) continue;
      }
      shownRows++;

      const tr = document.createElement("tr");
      const rh = document.createElement("td");
      rh.className = "row-hdr";
      rh.textContent = String(r + 1);
      tr.appendChild(rh);

      for (let c = 0; c < cols; c++) {
        const cellKey = `${r}:${c}`;
        if (mergeMaps.covered.has(cellKey)) continue;

        const td = document.createElement("td");
        const mergeInfo = mergeMaps.anchors.get(cellKey);
        if (mergeInfo) {
          if (mergeInfo.colSpan > 1) td.colSpan = mergeInfo.colSpan;
          if (mergeInfo.rowSpan > 1) td.rowSpan = mergeInfo.rowSpan;
          td.classList.add("merged-cell");
        }

        const val = String(rowData[c] ?? "");
        if (q && val.toLowerCase().includes(q)) {
          matchCount++;
          appendHighlightedText(td, val, q);
        } else {
          td.textContent = val;
        }
        if (val !== "" && !Number.isNaN(Number(val))) {
          td.classList.add("num");
        }
        if (r === 0) {
          td.style.fontWeight = "600";
        }
        if (range && r >= range.r1 && r <= range.r2 && c >= range.c1 && c <= range.c2) {
          td.classList.add("selected-cell");
        }
        td.addEventListener("click", (ev) => {
          if (ev.shiftKey && anchorCell) {
            focusCell = { r, c };
          } else {
            anchorCell = { r, c };
            focusCell = { r, c };
          }
          renderActiveSheet();
          emitRangeSelection();
        });
        if (canEditCsv) {
          td.title = "Double-click to edit cell";
          td.addEventListener("dblclick", (ev) => {
            ev.stopPropagation();
            startCellEdit(td, r, c);
          });
        }
        tr.appendChild(td);
      }
      tbody.appendChild(tr);
    }

    table.appendChild(tbody);
    scrollArea.innerHTML = "";
    scrollArea.appendChild(table);

    if (!anchorCell) {
      const editHint = canEditCsv ? " • Double-click cell to edit" : "";
      statsEl.textContent = `${sh.rows.length} rows × ${sh.colCount} cols${sh.rows.length > maxRenderRows ? ` (showing first ${maxRenderRows})` : ""}${editHint}`;
    }

    tabsEl.innerHTML = "";
    sheets.forEach((s, idx) => {
      const btn = document.createElement("button");
      btn.className = `sheet-tab${idx === activeIdx ? " active" : ""}`;
      btn.textContent = s.name;
      btn.addEventListener("click", () => switchSheet(idx));
      tabsEl.appendChild(btn);
    });

    return matchCount;
  }

  function switchSheet(idx) {
    activeIdx = idx;
    anchorCell = null;
    focusCell = null;
    options.onSelectionChange?.(null);
    const hits = renderActiveSheet();
    options.onSearchCount?.(filterQuery.trim() ? hits : null);
  }

  stageEl.innerHTML = "";
  stageEl.appendChild(wrapper);
  renderActiveSheet();

  return {
    outline: sheets.map((s, idx) => ({
      id: `sheet-${idx}`,
      level: 1,
      text: `${s.name} (${s.rows.length}r)`,
      onSelect: () => switchSheet(idx)
    })),
    setFilter: (q) => {
      filterQuery = q;
      const hits = renderActiveSheet();
      return q.trim() ? hits : 0;
    },
    isDirty: () => dirtyCsv,
    dispose: () => {}
  };
}
