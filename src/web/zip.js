/**
 * Zero-dependency browser OOXML/ZIP reader & shared XML DOM helpers powered by
 * Chromium's native `DecompressionStream` and `DOMParser`.
 */

const MIME_BY_EXT = {
  png: "image/png",
  jpg: "image/jpeg",
  jpeg: "image/jpeg",
  gif: "image/gif",
  svg: "image/svg+xml",
  webp: "image/webp",
  bmp: "image/bmp"
};

export function base64ToUint8Array(b64) {
  const bin = atob(String(b64).replace(/\s+/g, ""));
  const out = new Uint8Array(bin.length);
  for (let i = 0; i < bin.length; i++) {
    out[i] = bin.charCodeAt(i);
  }
  return out;
}

export async function inflateBytes(compressed, format = "deflate-raw") {
  const ds = new DecompressionStream(format);
  const writer = ds.writable.getWriter();
  const reader = ds.readable.getReader();

  const writePromise = (async () => {
    try {
      await writer.write(compressed);
      await writer.close();
    } catch {
      // Ignore downstream abort; reader surfaces the error
    }
  })();

  const chunks = [];
  let total = 0;
  try {
    while (true) {
      const { value, done } = await reader.read();
      if (done) break;
      chunks.push(value);
      total += value.byteLength;
    }
  } finally {
    await writePromise;
  }

  const merged = new Uint8Array(total);
  let offset = 0;
  for (const c of chunks) {
    merged.set(c, offset);
    offset += c.byteLength;
  }
  return merged;
}

export function qLocal(node, localName) {
  if (!node || !node.children) return null;
  for (const child of node.children) {
    if (child.localName === localName) return child;
  }
  return null;
}

export function qAllLocal(node, localName) {
  const out = [];
  if (!node || !node.children) return out;
  for (const child of node.children) {
    if (child.localName === localName) out.push(child);
  }
  return out;
}

export function findFirstLocal(root, localName) {
  if (!root) return null;
  for (const el of root.getElementsByTagName("*")) {
    if (el.localName === localName) return el;
  }
  return null;
}

export function attrVal(el, name) {
  if (!el || !el.attributes) return null;
  for (const a of el.attributes) {
    if (a.localName === name || a.name === name) return a.value;
  }
  return null;
}

export function resolveRelPath(baseXmlPath, target) {
  if (!target) return "";
  if (/^https?:\/\/|^mailto:/i.test(target)) return target;
  if (target.startsWith("/")) return target.slice(1);
  const parts = baseXmlPath.split("/");
  parts.pop();
  for (const seg of target.split("/")) {
    if (!seg || seg === ".") continue;
    if (seg === "..") parts.pop();
    else parts.push(seg);
  }
  return parts.join("/");
}

export function parseRelsXml(relsDoc, baseXmlPath) {
  const map = new Map();
  if (!relsDoc) return map;
  for (const rel of relsDoc.getElementsByTagName("*")) {
    if (rel.localName !== "Relationship") continue;
    const id = rel.getAttribute("Id");
    const target = rel.getAttribute("Target");
    const mode = rel.getAttribute("TargetMode");
    const type = rel.getAttribute("Type") || "";
    if (id && target) {
      map.set(id, {
        target: mode === "External" ? target : resolveRelPath(baseXmlPath, target),
        external: mode === "External",
        type
      });
    }
  }
  return map;
}

export function parseThemeColorScheme(themeXml) {
  const colors = new Map();
  if (!themeXml) return colors;
  const clrScheme = findFirstLocal(themeXml, "clrScheme");
  if (!clrScheme) return colors;
  for (const child of clrScheme.children) {
    const name = child.localName;
    const srgb = findFirstLocal(child, "srgbClr");
    const sysClr = findFirstLocal(child, "sysClr");
    const hex = srgb?.getAttribute("val") || sysClr?.getAttribute("lastClr");
    if (hex && /^[0-9a-fA-F]{6}$/.test(hex)) {
      colors.set(name, `#${hex}`);
    }
  }
  // Common Word/PowerPoint aliases
  if (colors.has("dk1") && !colors.has("tx1")) colors.set("tx1", colors.get("dk1"));
  if (colors.has("lt1") && !colors.has("bg1")) colors.set("bg1", colors.get("lt1"));
  if (colors.has("dk2") && !colors.has("tx2")) colors.set("tx2", colors.get("dk2"));
  if (colors.has("lt2") && !colors.has("bg2")) colors.set("bg2", colors.get("lt2"));
  if (colors.has("dk1") && !colors.has("text1")) colors.set("text1", colors.get("dk1"));
  if (colors.has("lt1") && !colors.has("background1")) colors.set("background1", colors.get("lt1"));
  return colors;
}

export async function openZipArchive(bytes) {
  const u8 = bytes instanceof Uint8Array ? bytes : new Uint8Array(bytes);
  const view = new DataView(u8.buffer, u8.byteOffset, u8.byteLength);

  let eocd = -1;
  const minPos = Math.max(0, u8.byteLength - 65557);
  for (let i = u8.byteLength - 22; i >= minPos; i--) {
    if (view.getUint32(i, true) === 0x06054b50) {
      eocd = i;
      break;
    }
  }
  if (eocd < 0) {
    throw new Error("Invalid OOXML archive (missing ZIP Central Directory).");
  }

  const totalEntries = view.getUint16(eocd + 10, true);
  const cdOffset = view.getUint32(eocd + 16, true);
  const decoder = new TextDecoder("utf-8");
  const index = new Map();
  const blobUrls = [];

  let ptr = cdOffset;
  for (let i = 0; i < totalEntries && ptr + 46 <= u8.byteLength; i++) {
    if (view.getUint32(ptr, true) !== 0x02014b50) break;
    const method = view.getUint16(ptr + 10, true);
    const compSize = view.getUint32(ptr + 20, true);
    const uncompSize = view.getUint32(ptr + 24, true);
    const nameLen = view.getUint16(ptr + 28, true);
    const extraLen = view.getUint16(ptr + 30, true);
    const commentLen = view.getUint16(ptr + 32, true);
    const localOffset = view.getUint32(ptr + 42, true);

    const name = decoder
      .decode(u8.subarray(ptr + 46, ptr + 46 + nameLen))
      .replace(/^\/+/, "");
    ptr += 46 + nameLen + extraLen + commentLen;

    if (localOffset + 30 > u8.byteLength) continue;
    const lfNameLen = view.getUint16(localOffset + 26, true);
    const lfExtraLen = view.getUint16(localOffset + 28, true);
    const dataStart = localOffset + 30 + lfNameLen + lfExtraLen;
    if (dataStart + compSize > u8.byteLength) continue;
    index.set(name, { method, compSize, uncompSize, dataStart });
  }

  async function readBytes(entryName) {
    const normalized = entryName.replace(/^\/+/, "");
    const meta = index.get(normalized);
    if (!meta) return null;
    const slice = u8.subarray(meta.dataStart, meta.dataStart + meta.compSize);
    if (meta.method === 0) return slice;
    if (meta.method === 8) return inflateBytes(slice, "deflate-raw");
    throw new Error(`Unsupported ZIP compression method ${meta.method} in ${normalized}`);
  }

  async function readText(entryName) {
    const raw = await readBytes(entryName);
    if (!raw) return null;
    return decoder.decode(raw);
  }

  async function readXml(entryName) {
    const xmlStr = await readText(entryName);
    if (!xmlStr) return null;
    const doc = new DOMParser().parseFromString(xmlStr, "application/xml");
    if (doc.querySelector("parsererror")) {
      return null;
    }
    return doc;
  }

  async function readBlobUrl(entryName) {
    const raw = await readBytes(entryName);
    if (!raw) return null;
    const ext = (entryName.split(".").pop() || "").toLowerCase();
    const mime = MIME_BY_EXT[ext] || "application/octet-stream";
    const url = URL.createObjectURL(new Blob([raw], { type: mime }));
    blobUrls.push(url);
    return url;
  }

  return {
    entries: () => Array.from(index.keys()),
    has: (name) => index.has(name.replace(/^\/+/, "")),
    readBytes,
    readText,
    readXml,
    readBlobUrl,
    dispose: () => {
      for (const u of blobUrls) URL.revokeObjectURL(u);
      blobUrls.length = 0;
    }
  };
}
