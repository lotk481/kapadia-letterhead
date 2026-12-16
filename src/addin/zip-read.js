/**
 * Reads word/document.xml from a docx (ZIP) and reports whether the first
 * section uses a different first page. Browser-safe: no Node APIs.
 */

const EOCD = 0x06054b50;
const CENTRAL = 0x02014b50;

function asBytes(input) {
  if (input instanceof Uint8Array) return new Uint8Array(input);
  if (input instanceof ArrayBuffer) return new Uint8Array(input);
  throw new Error("Expected document bytes.");
}

function findEocd(data) {
  const view = new DataView(data.buffer, data.byteOffset, data.byteLength);
  const min = Math.max(0, data.length - 22 - 65535);
  for (let i = data.length - 22; i >= min; i--) {
    if (view.getUint32(i, true) === EOCD) return i;
  }
  return -1;
}

async function inflateRaw(bytes) {
  const stream = new Blob([bytes]).stream().pipeThrough(new DecompressionStream("deflate-raw"));
  const buf = await new Response(stream).arrayBuffer();
  return new Uint8Array(buf);
}

async function readZipEntry(data, wanted) {
  const view = new DataView(data.buffer, data.byteOffset, data.byteLength);
  const eocd = findEocd(data);
  if (eocd < 0) return null;
  const count = view.getUint16(eocd + 10, true);
  let p = view.getUint32(eocd + 16, true);
  for (let n = 0; n < count; n++) {
    if (p + 46 > data.length || view.getUint32(p, true) !== CENTRAL) return null;
    const method = view.getUint16(p + 10, true);
    const compSize = view.getUint32(p + 20, true);
    const nameLen = view.getUint16(p + 28, true);
    const extraLen = view.getUint16(p + 30, true);
    const commentLen = view.getUint16(p + 32, true);
    const localOff = view.getUint32(p + 42, true);
    const name = new TextDecoder().decode(data.subarray(p + 46, p + 46 + nameLen));
    if (name === wanted) {
      if (localOff + 30 > data.length) return null;
      const localNameLen = view.getUint16(localOff + 26, true);
      const localExtraLen = view.getUint16(localOff + 28, true);
      const start = localOff + 30 + localNameLen + localExtraLen;
      const comp = data.subarray(start, start + compSize);
      if (method === 0) return comp;
      if (method === 8) return inflateRaw(comp);
      return null;
    }
    p += 46 + nameLen + extraLen + commentLen;
  }
  return null;
}

export async function firstSectionHasTitlePg(bytes) {
  const data = asBytes(bytes);
  const xmlBytes = await readZipEntry(data, "word/document.xml");
  if (!xmlBytes) return null;
  const xml = new TextDecoder().decode(xmlBytes);
  const match = xml.match(/<w:sectPr\b[^>]*(?:\/>|>[\s\S]*?<\/w:sectPr>)/);
  if (!match) return null;
  return match[0].includes("<w:titlePg");
}

function concat(parts) {
  let length = 0;
  for (const part of parts) length += part.length;
  const out = new Uint8Array(length);
  let offset = 0;
  for (const part of parts) {
    out.set(part, offset);
    offset += part.length;
  }
  return out;
}

function crc32(bytes) {
  let c = 0xffffffff;
  for (let i = 0; i < bytes.length; i++) {
    c ^= bytes[i];
    for (let k = 0; k < 8; k++) c = (c >>> 1) ^ (0xedb88320 & -(c & 1));
  }
  return ~c >>> 0;
}

async function deflateRaw(bytes) {
  const stream = new Blob([bytes]).stream().pipeThrough(new CompressionStream("deflate-raw"));
  const buf = await new Response(stream).arrayBuffer();
  return new Uint8Array(buf);
}

export async function readAllEntries(data) {
  const view = new DataView(data.buffer, data.byteOffset, data.byteLength);
  const eocd = findEocd(data);
  if (eocd < 0) throw new Error("ZIP end of directory not found.");
  const count = view.getUint16(eocd + 10, true);
  let p = view.getUint32(eocd + 16, true);
  const entries = [];
  for (let n = 0; n < count; n++) {
    if (p + 46 > data.length || view.getUint32(p, true) !== CENTRAL) {
      throw new Error("Bad ZIP central directory.");
    }
    const method = view.getUint16(p + 10, true);
    const compSize = view.getUint32(p + 20, true);
    const nameLen = view.getUint16(p + 28, true);
    const extraLen = view.getUint16(p + 30, true);
    const commentLen = view.getUint16(p + 32, true);
    const localOff = view.getUint32(p + 42, true);
    const name = new TextDecoder().decode(data.subarray(p + 46, p + 46 + nameLen));
    const localNameLen = view.getUint16(localOff + 26, true);
    const localExtraLen = view.getUint16(localOff + 28, true);
    const start = localOff + 30 + localNameLen + localExtraLen;
    const comp = data.subarray(start, start + compSize);
    let bytes;
    if (method === 0) bytes = comp;
    else if (method === 8) bytes = await inflateRaw(comp);
    else throw new Error("Unsupported ZIP method " + method);
    entries.push({ name, data: bytes });
    p += 46 + nameLen + extraLen + commentLen;
  }
  return entries;
}

export async function writeZip(entries) {
  const locals = [];
  const centrals = [];
  let offset = 0;
  for (const entry of entries) {
    const name = new TextEncoder().encode(entry.name);
    const data = entry.data instanceof Uint8Array ? entry.data : new Uint8Array(entry.data);
    const compressed = await deflateRaw(data);
    const useDeflate = compressed.length < data.length;
    const method = useDeflate ? 8 : 0;
    const payload = useDeflate ? compressed : data;
    const crc = crc32(data);
    const local = new Uint8Array(30);
    const localView = new DataView(local.buffer);
    localView.setUint32(0, 0x04034b50, true);
    localView.setUint16(4, 20, true);
    localView.setUint16(8, method, true);
    localView.setUint16(12, 0x5d8f, true);
    localView.setUint32(14, crc, true);
    localView.setUint32(18, payload.length, true);
    localView.setUint32(22, data.length, true);
    localView.setUint16(26, name.length, true);
    const localRecord = concat([local, name, payload]);
    const central = new Uint8Array(46);
    const centralView = new DataView(central.buffer);
    centralView.setUint32(0, CENTRAL, true);
    centralView.setUint16(4, 20, true);
    centralView.setUint16(6, 20, true);
    centralView.setUint16(10, method, true);
    centralView.setUint16(14, 0x5d8f, true);
    centralView.setUint32(16, crc, true);
    centralView.setUint32(20, payload.length, true);
    centralView.setUint32(24, data.length, true);
    centralView.setUint16(28, name.length, true);
    centralView.setUint32(42, offset, true);
    locals.push(localRecord);
    centrals.push(concat([central, name]));
    offset += localRecord.length;
  }
  const centralDir = concat(centrals);
  const eocd = new Uint8Array(22);
  const eocdView = new DataView(eocd.buffer);
  eocdView.setUint32(0, EOCD, true);
  eocdView.setUint16(8, entries.length, true);
  eocdView.setUint16(10, entries.length, true);
  eocdView.setUint32(12, centralDir.length, true);
  eocdView.setUint32(16, offset, true);
  return concat([...locals, centralDir, eocd]);
}

export async function readZipDocumentXml(input) {
  const bytes = await readZipEntry(asBytes(input), "word/document.xml");
  if (!bytes) throw new Error("ZIP entry not found: word/document.xml");
  return new TextDecoder().decode(bytes);
}

export async function replaceZipEntry(input, wanted, replacement) {
  const data = asBytes(input);
  const entries = await readAllEntries(data);
  let found = false;
  const next = entries.map((entry) => {
    if (entry.name !== wanted) return entry;
    found = true;
    const bytes = typeof replacement === "string" ? new TextEncoder().encode(replacement) : replacement;
    return { name: entry.name, data: bytes };
  });
  if (!found) throw new Error("ZIP entry not found: " + wanted);
  return writeZip(next);
}
