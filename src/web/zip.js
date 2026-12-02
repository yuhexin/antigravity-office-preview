/**
 * Zero-dependency browser OOXML/ZIP reader powered by Chromium's native
 * `DecompressionStream("deflate-raw")` and `DOMParser`.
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

async function inflateRawBytes(compressed) {
  const ds = new DecompressionStream("deflate-raw");
  const writer = ds.writable.getWriter();
  writer.write(compressed);
  writer.close();
  const reader = ds.readable.getReader();
  const chunks = [];
  let total = 0;
  while (true) {
    const { value, done } = await reader.read();
    if (done) break;
    chunks.push(value);
    total += value.byteLength;
  }
  const merged = new Uint8Array(total);
  let offset = 0;
  for (const c of chunks) {
    merged.set(c, offset);
    offset += c.byteLength;
  }
  return merged;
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

    const name = decoder.decode(u8.subarray(ptr + 46, ptr + 46 + nameLen));
    ptr += 46 + nameLen + extraLen + commentLen;

    if (localOffset + 30 > u8.byteLength) continue;
    const lfNameLen = view.getUint16(localOffset + 26, true);
    const lfExtraLen = view.getUint16(localOffset + 28, true);
    const dataStart = localOffset + 30 + lfNameLen + lfExtraLen;
    index.set(name, { method, compSize, uncompSize, dataStart });
  }

  async function readBytes(entryName) {
    const normalized = entryName.replace(/^\/+/, "");
    const meta = index.get(normalized);
    if (!meta) return null;
    const slice = u8.subarray(meta.dataStart, meta.dataStart + meta.compSize);
    if (meta.method === 0) return slice;
    if (meta.method === 8) return inflateRawBytes(slice);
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
    return new DOMParser().parseFromString(xmlStr, "application/xml");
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

export function resolveRelPath(baseXmlPath, target) {
  if (!target) return "";
  if (/^https?:\/\/|^mailto:/i.test(target)) return target;
  if (target.startsWith("/")) return target.slice(1);
  const parts = baseXmlPath.split("/");
  parts.pop(); // remove filename
  for (const seg of target.split("/")) {
    if (!seg || seg === ".") continue;
    if (seg === "..") parts.pop();
    else parts.push(seg);
  }
  return parts.join("/");
}
