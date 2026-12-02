/**
 * Smart PDF Inspector & Antigravity Native Side-Pane Bridge
 * Extracts document metadata, page count, and readable text excerpts offline,
 * and bridges directly to Antigravity's native PDF tab (`toggle-aux-pane`).
 */

export async function renderPdf(bytes, fileInfo, stageEl, bridge) {
  const latin = new TextDecoder("iso-8859-1").decode(bytes);
  const pageMatches = latin.match(/\/Type\s*\/Page\b/g);
  const pageCount = pageMatches ? pageMatches.length : 1;

  // Extract literal PDF text strings `(Hello)` where uncompressed
  const snippets = [];
  const tjRegex = /\(([^()\\]{3,160})\)\s*Tj/g;
  let m;
  while ((m = tjRegex.exec(latin)) !== null && snippets.length < 60) {
    const clean = m[1].replace(/[^\x20-\x7E\u4e00-\u9fa5]/g, "").trim();
    if (clean.length >= 3) snippets.push(clean);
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
  meta.textContent = `Pages: ~${pageCount}  •  Size: ${((bytes.byteLength || 0) / 1024).toFixed(1)} KB`;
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
        // Fallback no-op if surface has no aux pane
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
      : "Compressed PDF stream loaded. Click the button above to open full vector rendering in Antigravity's native file tab, or select sections to reference in chat.";
  card.appendChild(body);

  wrap.appendChild(card);
  stageEl.innerHTML = "";
  stageEl.appendChild(wrap);

  return {
    outline: [{ id: "pdf-top", level: 1, text: `PDF (${pageCount} page(s))` }],
    dispose: () => {}
  };
}
