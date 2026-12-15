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
