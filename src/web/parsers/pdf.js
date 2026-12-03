/**
 * Offline PDF Text Inspector & Antigravity Native Side-Pane Bridge
 * Inflates FlateDecode streams via Chromium `DecompressionStream` to extract
 * readable `Tj` / `TJ` text operators alongside a native vector PDF tab button.
 */

import { inflateBytes } from "../zip.js";

function unescapePdfString(raw) {
  return raw
    .replace(/\\n/g, "\n")
    .replace(/\\r/g, "\r")
    .replace(/\\t/g, "\t")
    .replace(/\\\(/g, "(")
    .replace(/\\\)/g, ")")
    .replace(/\\\\/g, "\\")
    .replace(/\\([0-7]{1,3})/g, (_, oct) => String.fromCharCode(parseInt(oct, 8)));
}

function extractPdfStringsFromStream(text, out) {
  // Match literal `(text) Tj`
  const tjRegex = /\(([^()\\]*(?:\\.[^()\\]*)*)\)\s*Tj/g;
  let m;
  while ((m = tjRegex.exec(text)) !== null && out.length < 180) {
    const clean = unescapePdfString(m[1]).replace(/[\x00-\x08\x0b-\x1f]/g, "").trim();
    if (clean.length >= 2) out.push(clean);
  }

  // Match array `[(a) -20 (b)] TJ`
  const tjArrRegex = /\[((?:[^[\]]*?))\]\s*TJ/g;
  while ((m = tjArrRegex.exec(text)) !== null && out.length < 180) {
    const inner = m[1];
    const parts = [];
    const litRegex = /\(([^()\\]*(?:\\.[^()\\]*)*)\)/g;
    let lm;
    while ((lm = litRegex.exec(inner)) !== null) {
      parts.push(unescapePdfString(lm[1]));
    }
    const joined = parts.join("").replace(/[\x00-\x08\x0b-\x1f]/g, "").trim();
    if (joined.length >= 2) out.push(joined);
  }
}

function indexOfAscii(haystack, needle, fromIndex) {
  outer: for (let i = fromIndex; i <= haystack.length - needle.length; i++) {
    for (let j = 0; j < needle.length; j++) {
      if (haystack[i + j] !== needle.charCodeAt(j)) continue outer;
    }
    return i;
  }
  return -1;
}

export async function renderPdf(bytes, fileInfo, stageEl, bridge) {
  const u8 = bytes instanceof Uint8Array ? bytes : new Uint8Array(bytes);
  const latin = new TextDecoder("iso-8859-1").decode(u8);
  const pageMatches = latin.match(/\/Type\s*\/Page\b(?!s)/g);
  const pageCount = pageMatches ? pageMatches.length : 1;

  const snippets = [];
  extractPdfStringsFromStream(latin, snippets);

  // Inflate up to 12 FlateDecode streams (capped at 2 MiB) for real-world PDFs
  if (snippets.length < 12) {
    let cursor = 0;
    let inflatedStreams = 0;
    let totalInflatedBytes = 0;
    while (inflatedStreams < 12 && totalInflatedBytes < 2 * 1024 * 1024 && snippets.length < 180) {
      const sPos = indexOfAscii(u8, "stream", cursor);
      if (sPos < 0) break;
      let start = sPos + 6;
      if (u8[start] === 13 && u8[start + 1] === 10) start += 2;
      else if (u8[start] === 10 || u8[start] === 13) start += 1;

      const ePos = indexOfAscii(u8, "endstream", start);
      if (ePos < 0) break;
      cursor = ePos + 9;

      const headerChunk = latin.slice(Math.max(0, sPos - 260), sPos);
      if (!/\/FlateDecode/.test(headerChunk)) continue;

      let rawSlice = u8.subarray(start, ePos);
      while (rawSlice.length > 0 && (rawSlice[rawSlice.length - 1] === 10 || rawSlice[rawSlice.length - 1] === 13)) {
        rawSlice = rawSlice.subarray(0, rawSlice.length - 1);
      }
      if (rawSlice.length < 4 || rawSlice.length > 512 * 1024) continue;

      inflatedStreams++;
      try {
        let plainBytes;
        try {
          plainBytes = await inflateBytes(rawSlice, "deflate");
        } catch {
          plainBytes = await inflateBytes(rawSlice, "deflate-raw");
        }
        totalInflatedBytes += plainBytes.byteLength;
        const streamText = new TextDecoder("iso-8859-1").decode(plainBytes);
        extractPdfStringsFromStream(streamText, snippets);
      } catch {
        // Ignore non-text or non-zlib stream
      }
    }
  }

  const wrap = document.createElement("div");
  wrap.className = "docx-container";

  const card = document.createElement("article");
  card.className = "docx-page";

  const title = document.createElement("h2");
  title.textContent = fileInfo?.name || "PDF Document";
  card.appendChild(title);

  const meta = document.createElement("p");
  meta.style.color = "var(--text-secondary)";
  meta.textContent = `Pages: ~${pageCount}  •  Size: ${((u8.byteLength || 0) / 1024).toFixed(1)} KB`;
  card.appendChild(meta);

  if (fileInfo?.uri && !bridge?.standalone) {
    const nativeBtn = document.createElement("button");
    nativeBtn.className = "btn btn-primary";
    nativeBtn.style.margin = "8px 0 16px";
    nativeBtn.textContent = "Open Full Vector PDF in Native Antigravity Tab ↗";
    nativeBtn.onclick = async () => {
      try {
        await bridge.openNativeFileView(fileInfo.uri);
      } catch {
        // Ignore on global view without side pane
      }
    };
    card.appendChild(nativeBtn);
  }

  const sub = document.createElement("h3");
  sub.textContent = "Extracted Text Preview";
  card.appendChild(sub);

  const body = document.createElement("p");
  body.textContent =
    snippets.length > 0
      ? snippets.join(" ")
      : "This PDF uses custom font encodings or scanned images. Use the button above to view full vector rendering in Antigravity's native PDF tab.";
  card.appendChild(body);

  wrap.appendChild(card);
  stageEl.innerHTML = "";
  stageEl.appendChild(wrap);

  return {
    outline: [{ id: "pdf-top", level: 1, text: `PDF (~${pageCount} page(s))` }],
    searchRoot: card,
    dispose: () => {}
  };
}
