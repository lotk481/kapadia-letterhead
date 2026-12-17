var KapadiaLetterhead = (() => {
  var __defProp = Object.defineProperty;
  var __getOwnPropDesc = Object.getOwnPropertyDescriptor;
  var __getOwnPropNames = Object.getOwnPropertyNames;
  var __hasOwnProp = Object.prototype.hasOwnProperty;
  var __export = (target, all) => {
    for (var name in all)
      __defProp(target, name, { get: all[name], enumerable: true });
  };
  var __copyProps = (to, from, except, desc) => {
    if (from && typeof from === "object" || typeof from === "function") {
      for (let key of __getOwnPropNames(from))
        if (!__hasOwnProp.call(to, key) && key !== except)
          __defProp(to, key, { get: () => from[key], enumerable: !(desc = __getOwnPropDesc(from, key)) || desc.enumerable });
    }
    return to;
  };
  var __toCommonJS = (mod) => __copyProps(__defProp({}, "__esModule", { value: true }), mod);

  // src/addin/entry.js
  var entry_exports = {};
  __export(entry_exports, {
    messages: () => messages,
    runInsert: () => runInsert,
    runRemove: () => runRemove
  });

  // src/addin/detect.js
  var STREET = "29 Walter Hammond Place";
  var CONTINUATION_NAME = "LAW OFFICES OF TEJAS S. KAPADIA PC";
  function isLetterhead(text) {
    const value = String(text || "");
    return value.includes(STREET) && /KAPADIA/i.test(value);
  }
  function isContinuationHeader(text) {
    const value = String(text || "");
    if (value.includes(STREET) || !value.includes(CONTINUATION_NAME)) return false;
    return /\bPage\b/i.test(value);
  }
  function isEmptyHeader(text) {
    return String(text || "").replace(/[\s\u0007\u000b\u00a0]+/g, "") === "";
  }

  // src/addin/apply.js
  async function insertLetterhead(session2, payload2) {
    if (!payload2 || !payload2.ooxml || !payload2.base64) {
      throw new Error("Letterhead payload is missing.");
    }
    const enabled = await session2.tryEnableDifferentFirstPage();
    let distance = enabled ? true : null;
    if (enabled && session2.headerDistanceIsTemplate) distance = await session2.headerDistanceIsTemplate();
    if ((!enabled || distance !== true) && session2.installFirstPageLetterhead) {
      const hadBody = await session2.removeBodyLetterhead();
      if (await session2.installFirstPageLetterhead(payload2)) {
        const primary = await session2.headerText("Primary");
        if (isLetterhead(primary)) await session2.clearHeader("Primary");
        return { placement: "first-page", differentFirstPage: true, method: "document-replace" };
      }
      if (hadBody) console.warn("Re-inserting the body letterhead after the header could not be placed.");
    }
    const known = enabled ? true : await session2.peekDifferentFirstPage();
    if (known === true) {
      const leftTwips = session2.firstSectionLeftMarginTwips ? await session2.firstSectionLeftMarginTwips() : NaN;
      await session2.replaceHeader("FirstPage", payload2, { leftTwips });
      await writeContinuationHeader(session2, payload2);
      await session2.removeBodyLetterhead();
      return { placement: "first-page", differentFirstPage: true };
    }
    await session2.upsertBodyLetterhead(payload2);
    for (const kind of ["FirstPage", "Primary"]) {
      const text = await session2.headerText(kind);
      if (isLetterhead(text)) await session2.clearHeader(kind);
    }
    return {
      placement: "body-first-page",
      differentFirstPage: known === false ? false : "unknown"
    };
  }
  async function writeContinuationHeader(session2, payload2) {
    if (!payload2.continuation) {
      const text2 = await session2.headerText("Primary");
      if (isLetterhead(text2)) await session2.clearHeader("Primary");
      return;
    }
    const text = await session2.headerText("Primary");
    if (!isEmptyHeader(text) && !isLetterhead(text) && !isContinuationHeader(text)) return;
    const page = session2.firstSectionPageTwips ? await session2.firstSectionPageTwips() : null;
    await session2.replaceHeader("Primary", payload2.continuation, { continuation: true, page });
  }
  async function removeLetterhead(session2) {
    let removed = await session2.removeBodyLetterhead();
    for (const kind of ["FirstPage", "Primary"]) {
      const text = await session2.headerText(kind);
      const ours = isLetterhead(text) || kind === "Primary" && isContinuationHeader(text);
      if (ours) {
        await session2.clearHeader(kind);
        removed = true;
      }
    }
    return { removed };
  }

  // src/addin/messages.js
  var messages = {
    inserted: "The letterhead is on the first page. The letter text was not changed.",
    removed: "The Kapadia Law letterhead was removed. The letter text was not changed.",
    none: "No Kapadia Law letterhead was found.",
    error: "The letterhead could not be inserted. If the document is protected or read-only, change that and try again."
  };

  // src/addin/zip-read.js
  var EOCD = 101010256;
  var CENTRAL = 33639248;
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
  async function firstSectionHasTitlePg(bytes) {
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
    let c = 4294967295;
    for (let i = 0; i < bytes.length; i++) {
      c ^= bytes[i];
      for (let k = 0; k < 8; k++) c = c >>> 1 ^ 3988292384 & -(c & 1);
    }
    return ~c >>> 0;
  }
  async function deflateRaw(bytes) {
    const stream = new Blob([bytes]).stream().pipeThrough(new CompressionStream("deflate-raw"));
    const buf = await new Response(stream).arrayBuffer();
    return new Uint8Array(buf);
  }
  async function readAllEntries(data) {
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
  async function writeZip(entries) {
    const locals = [];
    const centrals = [];
    let offset = 0;
    for (const entry of entries) {
      const name = new TextEncoder().encode(entry.name);
      const data = entry.data instanceof Uint8Array ? entry.data : new Uint8Array(entry.data);
      const compressed = await deflateRaw(data);
      const useDeflate = compressed.length < data.length;
      const method = useDeflate ? 8 : 0;
      const payload2 = useDeflate ? compressed : data;
      const crc = crc32(data);
      const local = new Uint8Array(30);
      const localView = new DataView(local.buffer);
      localView.setUint32(0, 67324752, true);
      localView.setUint16(4, 20, true);
      localView.setUint16(8, method, true);
      localView.setUint16(12, 23951, true);
      localView.setUint32(14, crc, true);
      localView.setUint32(18, payload2.length, true);
      localView.setUint32(22, data.length, true);
      localView.setUint16(26, name.length, true);
      const localRecord = concat([local, name, payload2]);
      const central = new Uint8Array(46);
      const centralView = new DataView(central.buffer);
      centralView.setUint32(0, CENTRAL, true);
      centralView.setUint16(4, 20, true);
      centralView.setUint16(6, 20, true);
      centralView.setUint16(10, method, true);
      centralView.setUint16(14, 23951, true);
      centralView.setUint32(16, crc, true);
      centralView.setUint32(20, payload2.length, true);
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
  async function readZipDocumentXml(input) {
    const bytes = await readZipEntry(asBytes(input), "word/document.xml");
    if (!bytes) throw new Error("ZIP entry not found: word/document.xml");
    return new TextDecoder().decode(bytes);
  }
  async function replaceZipEntry(input, wanted, replacement) {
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

  // src/letterhead/web-layout.mjs
  var WEB_PAGE_LEFT_TWIPS = 1267;
  var WEB_HEADER_TOP_TWIPS = 518;
  function documentOpenTag(documentXml) {
    const open = documentXml.match(/<w:document\b[^>]*>/);
    return open ? open[0] : '<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">';
  }
  function documentXmlForWeb(documentXml) {
    if (documentXml.includes("w:tblpPr")) return documentXml;
    const body = documentXml.match(/<w:body>([\s\S]*?)<w:sectPr/);
    const sect = documentXml.match(/<w:sectPr[\s\S]*<\/w:sectPr>/);
    if (!body || !sect) return documentXml;
    const inner = body[1];
    const tableEnd = inner.indexOf("</w:tbl>");
    if (tableEnd < 0 || !inner.includes("<w:tblPr>")) return documentXml;
    const table = inner.slice(0, tableEnd + "</w:tbl>".length);
    const rest = inner.slice(tableEnd + "</w:tbl>".length).trim();
    const row = '<w:tr><w:tc><w:tcPr><w:tcW w:w="9706" w:type="dxa"/><w:gridSpan w:val="3"/></w:tcPr>' + rest + "</w:tc></w:tr>";
    const floated = table.slice(0, -"</w:tbl>".length).replace(
      "<w:tblPr>",
      `<w:tblPr><w:tblpPr w:horzAnchor="page" w:vertAnchor="page" w:tblpX="${WEB_PAGE_LEFT_TWIPS}" w:tblpY="${WEB_HEADER_TOP_TWIPS}" w:leftFromText="0" w:rightFromText="0" w:topFromText="0" w:bottomFromText="0"/>`
    ) + row + "</w:tbl>";
    const declaration = documentXml.startsWith("<?xml") ? documentXml.slice(0, documentXml.indexOf("?>") + 2) + "\n" : "";
    return `${declaration}${documentOpenTag(documentXml)}<w:body>${floated}${sect[0]}</w:body></w:document>`;
  }
  function ooxmlForWeb(ooxml) {
    const part = ooxml.match(
      /(<pkg:part pkg:name="\/word\/document.xml"[\s\S]*?<pkg:xmlData>)([\s\S]*?)(<\/pkg:xmlData>)/
    );
    if (!part) throw new Error("Letterhead package is missing document.xml.");
    const xml = documentXmlForWeb(part[2]).replace(/^\s*<\?xml[^?]*\?>/, "");
    return ooxml.slice(0, part.index) + part[1] + xml + part[3] + ooxml.slice(part.index + part[0].length);
  }
  function bytesToBase64(bytes) {
    let bin = "";
    const step = 32768;
    for (let i = 0; i < bytes.length; i += step) {
      bin += String.fromCharCode(...bytes.subarray(i, i + step));
    }
    return btoa(bin);
  }
  function base64ToBytes(value) {
    const bin = atob(value);
    const out = new Uint8Array(bin.length);
    for (let i = 0; i < bin.length; i++) out[i] = bin.charCodeAt(i) & 255;
    return out;
  }
  async function base64ForWeb(base64) {
    const bytes = base64ToBytes(base64);
    const xml = documentXmlForWeb(await readZipDocumentXml(bytes));
    const next = await replaceZipEntry(bytes, "word/document.xml", xml);
    return bytesToBase64(next);
  }
  async function layoutBodyForWeb(payload2) {
    const [ooxml, base64] = await Promise.all([
      Promise.resolve(ooxmlForWeb(payload2.ooxml)),
      base64ForWeb(payload2.base64)
    ]);
    return { ooxml, base64 };
  }

  // src/letterhead/continuation.mjs
  var CONTINUATION_PART = "word/kapadiaContinuation1.xml";
  var CONTINUATION_REL_ID = "rIdKapadiaContinuation1";
  var HEADER_CENTER_TAB_TWIPS = 4680;
  var REL_HEADER = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/header";
  var CT_HEADER = "application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml";
  var enc = (s) => new TextEncoder().encode(s);
  var dec = (b) => new TextDecoder().decode(b);
  function firstSectPr(xml) {
    const re = /<w:sectPr\b[^>]*\/>|<w:sectPr\b[^>]*>[\s\S]*?<\/w:sectPr>/;
    const m = re.exec(xml);
    return m ? { text: m[0], index: m.index } : null;
  }
  function continuationTabTwips(pageWidth, left, right) {
    const width = Number.isFinite(pageWidth) && pageWidth > 0 ? pageWidth : 12240;
    const leftTwips = Number.isFinite(left) ? left : 1440;
    const rightTwips = Number.isFinite(right) ? right : 1440;
    return width - leftTwips - rightTwips - 360;
  }
  async function continuationInsertBytes(headerXml) {
    const open = headerXml.indexOf("<w:hdr");
    const openEnd = headerXml.indexOf(">", open);
    const close = headerXml.lastIndexOf("</w:hdr>");
    const inner = openEnd >= 0 && close > openEnd ? headerXml.slice(openEnd + 1, close) : headerXml;
    const sentinel = '<w:p><w:pPr><w:spacing w:before="0" w:after="0" w:line="20" w:lineRule="exact"/><w:rPr><w:sz w:val="2"/><w:szCs w:val="2"/></w:rPr></w:pPr></w:p>';
    const documentXml = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body>' + inner + sentinel + '<w:sectPr><w:pgSz w:w="12240" w:h="15840"/></w:sectPr></w:body></w:document>';
    const types = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>';
    const rels = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>';
    return writeZip([
      { name: "[Content_Types].xml", data: enc(types) },
      { name: "_rels/.rels", data: enc(rels) },
      { name: "word/document.xml", data: enc(documentXml) }
    ]);
  }
  function continuationHeaderXml(xml, page) {
    const tab = continuationTabTwips(page && page.pageWidth, page && page.left, page && page.right);
    const tabs = '<w:tabs><w:tab w:val="clear" w:pos="' + HEADER_CENTER_TAB_TWIPS + '"/><w:tab w:pos="' + tab + '" w:val="right"/></w:tabs>';
    if (!xml.includes("<w:tabs>")) return xml;
    return xml.replace(/<w:tabs>[\s\S]*?<\/w:tabs>/, tabs);
  }
  function firstSectionPageBox(documentXml) {
    const found = firstSectPr(documentXml);
    if (!found) return { pageWidth: NaN, left: NaN, right: NaN };
    const width = found.text.match(/<w:pgSz\b[^>]*\bw:w="(\d+)"/);
    const left = found.text.match(/<w:pgMar\b[^>]*\bw:left="(-?\d+)"/);
    const right = found.text.match(/<w:pgMar\b[^>]*\bw:right="(-?\d+)"/);
    return {
      pageWidth: width ? Number(width[1]) : NaN,
      left: left ? Number(left[1]) : NaN,
      right: right ? Number(right[1]) : NaN
    };
  }
  function headerTextForDetect(xml) {
    const parts = [];
    const re = /<w:(?:t|instrText)\b[^>]*>([^<]*)<\/w:(?:t|instrText)>/g;
    let match;
    while (match = re.exec(xml)) {
      parts.push(match[1].replace(/&amp;/g, "&").replace(/&lt;/g, "<").replace(/&gt;/g, ">"));
    }
    return parts.join(" ");
  }
  function headerXmlIsEmpty(xml) {
    if (!xml) return true;
    if (/<w:(?:drawing|pict|object|fldSimple|fldChar)\b/.test(xml)) return false;
    return headerTextForDetect(xml).trim() === "";
  }
  function defaultHeaderIsReplaceable(xml) {
    if (headerXmlIsEmpty(xml)) return true;
    const text = headerTextForDetect(xml);
    return isLetterhead(text) || isContinuationHeader(text);
  }
  function relationships(rels) {
    return rels.match(/<Relationship\b[^>]*\/>/g) || [];
  }
  function relationshipTarget(rels, id) {
    for (const rel of relationships(rels)) {
      const found = rel.match(/\bId="([^"]+)"/);
      if (!found || found[1] !== id) continue;
      const target = rel.match(/\bTarget="([^"]+)"/);
      return target ? target[1] : null;
    }
    return null;
  }
  function headerPartName(target) {
    if (!target) return null;
    const clean = target.split("?")[0].replace(/\\/g, "/");
    if (clean.startsWith("/")) return clean.slice(1);
    if (clean.startsWith("word/")) return clean;
    return "word/" + clean.replace(/^\.\//, "");
  }
  function defaultHeaderId(sectPr) {
    const refs = sectPr.match(/<w:headerReference\b[^>]*\/>/g) || [];
    for (const ref of refs) {
      if (!/\bw:type="default"/.test(ref)) continue;
      const id = ref.match(/\br:id="([^"]+)"/);
      return id ? id[1] : null;
    }
    return null;
  }
  function addRelationship(rels, id, target) {
    if (relationshipTarget(rels, id)) return rels;
    const rel = '<Relationship Id="' + id + '" Type="' + REL_HEADER + '" Target="' + target + '"/>';
    return rels.includes("</Relationships>") ? rels.replace("</Relationships>", rel + "</Relationships>") : rels;
  }
  function addContentType(types, partName) {
    const mark = 'PartName="/' + partName + '"';
    if (types.includes(mark)) return types;
    return types.replace(
      "</Types>",
      '<Override PartName="/' + partName + '" ContentType="' + CT_HEADER + '"/></Types>'
    );
  }
  function withDefaultHeaderRef(documentXml, relId) {
    const found = firstSectPr(documentXml);
    if (!found || defaultHeaderId(found.text)) return documentXml;
    let sect = found.text;
    if (/^<w:sectPr\b[^>]*\/>$/.test(sect)) sect = sect.replace(/\/>$/, "></w:sectPr>");
    const ref = '<w:headerReference w:type="default" r:id="' + relId + '"/>';
    const first = sect.match(/<w:headerReference\b[^>]*w:type="first"[^>]*\/>/);
    sect = first ? sect.replace(first[0], first[0] + ref) : sect.replace(/^<w:sectPr\b[^>]*>/, (open) => open + ref);
    return documentXml.slice(0, found.index) + sect + documentXml.slice(found.index + found.text.length);
  }
  function installContinuationHeader(documentXml, relsXml, typesXml, byName, continuationXml) {
    const found = firstSectPr(documentXml);
    if (!found) return { documentXml, relsXml, typesXml };
    const page = firstSectionPageBox(documentXml);
    const headerXml = continuationHeaderXml(continuationXml, page);
    const existingId = defaultHeaderId(found.text);
    const set = (name, data) => {
      const bytes = typeof data === "string" ? enc(data) : data;
      if (byName.has(name)) byName.get(name).data = bytes;
      else byName.set(name, { name, data: bytes });
    };
    if (existingId) {
      const target = headerPartName(relationshipTarget(relsXml, existingId));
      if (target) {
        const entry = byName.get(target);
        const current = entry ? dec(entry.data) : "";
        if (entry && !defaultHeaderIsReplaceable(current)) return { documentXml, relsXml, typesXml };
        set(target, headerXml);
        return {
          documentXml,
          relsXml,
          typesXml: addContentType(typesXml, target)
        };
      }
      set(CONTINUATION_PART, headerXml);
      return {
        documentXml,
        relsXml: addRelationship(relsXml, existingId, "kapadiaContinuation1.xml"),
        typesXml: addContentType(typesXml, CONTINUATION_PART)
      };
    }
    set(CONTINUATION_PART, headerXml);
    return {
      documentXml: withDefaultHeaderRef(documentXml, CONTINUATION_REL_ID),
      relsXml: addRelationship(relsXml, CONTINUATION_REL_ID, "kapadiaContinuation1.xml"),
      typesXml: addContentType(typesXml, CONTINUATION_PART)
    };
  }

  // src/letterhead/first-page-header.mjs
  var HEADER_PART = "word/kapadiaLetterhead1.xml";
  var HEADER_RELS_PART = "word/_rels/kapadiaLetterhead1.xml.rels";
  var HEADER_REL_ID = "rIdKapadiaLetterhead1";
  var LOGO_PART = "word/media/kapadia_lh_logo1.png";
  var TEMPLATE_LEFT_TWIPS = 1267;
  var HEADER_DISTANCE_TWIPS = 518;
  var REL_HEADER2 = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/header";
  var CT_HEADER2 = "application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml";
  var R_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
  var enc2 = (s) => new TextEncoder().encode(s);
  var dec2 = (b) => new TextDecoder().decode(b);
  var AFTER_TITLEPG = ["w:textDirection", "w:bidi", "w:rtlGutter", "w:docGrid", "w:printerSettings", "w:sectPrChange"];
  function firstSectPr2(xml) {
    const re = /<w:sectPr\b[^>]*\/>|<w:sectPr\b[^>]*>[\s\S]*?<\/w:sectPr>/;
    const m = re.exec(xml);
    return m ? { text: m[0], index: m.index } : null;
  }
  function sectPrWithFirstPageHeader(sectPr) {
    let s = sectPr;
    if (/^<w:sectPr\b[^>]*\/>$/.test(s)) s = s.replace(/\/>$/, "></w:sectPr>");
    s = s.replace(/<w:headerReference\b[^>]*w:type="first"[^>]*\/>/g, "");
    const open = s.match(/^<w:sectPr\b[^>]*>/)[0];
    s = open + '<w:headerReference w:type="first" r:id="' + HEADER_REL_ID + '"/>' + s.slice(open.length);
    s = s.replace(/<w:titlePg\b[^>]*\/>/g, "");
    let at = -1;
    for (const tag of AFTER_TITLEPG) {
      const i = s.indexOf("<" + tag);
      if (i >= 0 && (at < 0 || i < at)) at = i;
    }
    if (at < 0) at = s.lastIndexOf("</w:sectPr>");
    s = s.slice(0, at) + "<w:titlePg/>" + s.slice(at);
    if (/<w:pgMar\b/.test(s)) {
      s = s.replace(
        /<w:pgMar\b[^>]*\/>/,
        (pg) => /w:header="/.test(pg) ? pg.replace(/w:header="[^"]*"/, 'w:header="' + HEADER_DISTANCE_TWIPS + '"') : pg.replace(/\/>$/, ' w:header="' + HEADER_DISTANCE_TWIPS + '"/>')
      );
    }
    return s;
  }
  function documentXmlWithFirstPageHeader(xml) {
    const found = firstSectPr2(xml);
    if (!found) throw new Error("The document has no section properties.");
    let out = xml.slice(0, found.index) + sectPrWithFirstPageHeader(found.text) + xml.slice(found.index + found.text.length);
    const docOpen = out.match(/<w:document\b[^>]*>/);
    if (docOpen && !/xmlns:r=/.test(docOpen[0])) {
      out = out.replace(docOpen[0], docOpen[0].replace(/>$/, ' xmlns:r="' + R_NS + '">'));
    }
    return out;
  }
  function relsWithHeader(rels) {
    let out = rels.replace(new RegExp('<Relationship\\b[^>]*Id="' + HEADER_REL_ID + '"[^>]*/>', "g"), "");
    const rel = '<Relationship Id="' + HEADER_REL_ID + '" Type="' + REL_HEADER2 + '" Target="kapadiaLetterhead1.xml"/>';
    return out.replace("</Relationships>", rel + "</Relationships>");
  }
  function contentTypesWithHeader(types) {
    let out = types;
    if (!/<Default\b[^>]*Extension="png"/i.test(out)) {
      out = out.replace(/(<Types\b[^>]*>)/, '$1<Default Extension="png" ContentType="image/png"/>');
    }
    if (!out.includes('PartName="/' + HEADER_PART + '"')) {
      out = out.replace("</Types>", '<Override PartName="/' + HEADER_PART + '" ContentType="' + CT_HEADER2 + '"/></Types>');
    }
    return out;
  }
  function headerRelsForPackage(headerRels) {
    return headerRels.replace(/Target="media\/[^"]+\.png"/, 'Target="media/kapadia_lh_logo1.png"');
  }
  function headerForLeftMargin(headerXml, leftTwips) {
    if (!Number.isFinite(leftTwips)) return headerXml;
    const ind = TEMPLATE_LEFT_TWIPS - leftTwips;
    const split = headerXml.indexOf("</w:tbl>");
    if (split < 0) return headerXml;
    const head = headerXml.slice(0, split).replace(
      /<w:jc w:val="center"\/><w:tblInd w:w="0" w:type="dxa"\/>/,
      '<w:jc w:val="left"/><w:tblInd w:w="' + ind + '" w:type="dxa"/>'
    );
    const tail = headerXml.slice(split).replace(/<w:tab w:pos="9346" w:val="right"\/>/g, '<w:tab w:pos="' + (9346 + ind) + '" w:val="right"/>').replace(
      /<w:ind w:left="0" w:right="0" w:firstLine="0"\/>/g,
      '<w:ind w:left="' + ind + '" w:right="' + ind + '" w:firstLine="0"/>'
    );
    return head + tail;
  }
  var PLAIN_SENTINEL_PARAGRAPH = '<w:p><w:pPr><w:spacing w:before="0" w:after="0" w:line="20" w:lineRule="exact"/><w:rPr><w:sz w:val="2"/><w:szCs w:val="2"/></w:rPr></w:pPr></w:p>';
  function headerPartForPage(headerXml, leftTwips) {
    let xml = headerForLeftMargin(headerXml, leftTwips);
    if (!xml.includes(PLAIN_SENTINEL_PARAGRAPH)) xml = xml.replace(/<\/w:hdr>\s*$/, PLAIN_SENTINEL_PARAGRAPH + "</w:hdr>");
    return xml;
  }
  function replaceBlockedReason(entries) {
    const text = (name) => {
      const entry = entries.find((item) => item.name === name);
      return entry ? dec2(entry.data) : "";
    };
    if (/<w:comment\b/.test(text("word/comments.xml"))) return "comments";
    if (hasRealNote(text("word/footnotes.xml"), "footnote")) return "footnotes";
    if (hasRealNote(text("word/endnotes.xml"), "endnote")) return "endnotes";
    for (const entry of entries) {
      if (!entry.name.startsWith("word/") || !entry.name.endsWith(".xml") || entry.name.includes("/_rels/")) continue;
      const xml = dec2(entry.data);
      if (/<w:sdt\b/.test(xml)) return "content controls";
      if (/<w:(?:ins|del|moveFrom|moveTo)\b/.test(xml)) return "tracked changes";
    }
    return "";
  }
  function hasRealNote(xml, kind) {
    if (!xml) return false;
    const re = new RegExp("<w:" + kind + '\\b[^>]*\\bw:id="(-?\\d+)"', "g");
    for (const match of xml.matchAll(re)) {
      if (Number(match[1]) > 0) return true;
    }
    return false;
  }
  function firstSectionLeftMargin(documentXml) {
    const found = firstSectPr2(documentXml);
    const m = found && found.text.match(/<w:pgMar\b[^>]*\bw:left="(-?\d+)"/);
    return m ? Number(m[1]) : NaN;
  }
  function headerWithoutLinks(headerXml) {
    return headerXml.replace(/<w:hyperlink\b[^>]*>/g, "").replace(/<\/w:hyperlink>/g, "");
  }
  async function addFirstPageLetterhead(docBytes, header, logo, options = {}) {
    const entries = await readAllEntries(docBytes instanceof Uint8Array ? docBytes : new Uint8Array(docBytes));
    const byName = new Map(entries.map((e) => [e.name, e]));
    const need = ["word/document.xml", "word/_rels/document.xml.rels", "[Content_Types].xml"];
    for (const n of need) if (!byName.has(n)) throw new Error("Document package is missing " + n);
    const originalDoc = dec2(byName.get("word/document.xml").data);
    let headerXml = headerPartForPage(header.xml, firstSectionLeftMargin(originalDoc));
    if (options.withoutLinks) headerXml = headerWithoutLinks(headerXml);
    const set = (name, data) => {
      const bytes = typeof data === "string" ? enc2(data) : data;
      if (byName.has(name)) byName.get(name).data = bytes;
      else {
        const e = { name, data: bytes };
        entries.push(e);
        byName.set(name, e);
      }
    };
    let documentXml = documentXmlWithFirstPageHeader(originalDoc);
    let relsXml = relsWithHeader(dec2(byName.get("word/_rels/document.xml.rels").data));
    let typesXml = contentTypesWithHeader(dec2(byName.get("[Content_Types].xml").data));
    if (options.continuationXml) {
      const installed = installContinuationHeader(documentXml, relsXml, typesXml, byName, options.continuationXml);
      documentXml = installed.documentXml;
      relsXml = installed.relsXml;
      typesXml = installed.typesXml;
      for (const [name, entry] of byName) if (!entries.some((item) => item.name === name)) entries.push(entry);
    }
    set("word/document.xml", documentXml);
    set("word/_rels/document.xml.rels", relsXml);
    set("[Content_Types].xml", typesXml);
    set(HEADER_PART, headerXml);
    set(HEADER_RELS_PART, headerRelsForPackage(header.rels));
    set(LOGO_PART, logo);
    return writeZip(entries);
  }

  // src/letterhead/header-range.mjs
  var LETTERHEAD_STYLE_ID = "KapadiaLetterhead";
  var LETTERHEAD_STYLE_NAME = "Kapadia Letterhead";
  var LETTERHEAD_STYLE_XML = '<w:style w:type="paragraph" w:customStyle="1" w:styleId="' + LETTERHEAD_STYLE_ID + '"><w:name w:val="' + LETTERHEAD_STYLE_NAME + '"/><w:uiPriority w:val="99"/><w:semiHidden/><w:pPr><w:widowControl w:val="0"/><w:snapToGrid w:val="0"/><w:spacing w:before="0" w:after="0" w:line="240" w:lineRule="auto"/><w:ind w:left="0" w:right="0" w:firstLine="0"/><w:contextualSpacing w:val="0"/></w:pPr><w:rPr><w:rFonts w:ascii="Calibri" w:hAnsi="Calibri" w:cs="Calibri" w:eastAsia="Calibri"/><w:color w:val="404040"/><w:sz w:val="18"/><w:szCs w:val="18"/></w:rPr></w:style>';
  var SENTINEL_PARAGRAPH = '<w:p><w:pPr><w:pStyle w:val="' + LETTERHEAD_STYLE_ID + '"/><w:spacing w:before="0" w:after="0" w:line="20" w:lineRule="exact"/><w:rPr><w:sz w:val="2"/><w:szCs w:val="2"/></w:rPr></w:pPr></w:p>';
  function styleParagraphs(xml, styleId = LETTERHEAD_STYLE_ID) {
    return xml.replace(/<w:p>(?!<w:pPr>)/g, "<w:p><w:pPr></w:pPr>").replace(/<w:p>\s*<w:pPr>(?!<w:pStyle)/g, '<w:p><w:pPr><w:pStyle w:val="' + styleId + '"/>').replace(/<w:pPr><\/w:pPr>/g, "");
  }
  var CONTINUATION_STYLE_ID = "KapadiaContinuation";
  var CONTINUATION_STYLE_NAME = "Kapadia Continuation";
  var CONTINUATION_STYLE_XML = '<w:style w:type="paragraph" w:customStyle="1" w:styleId="' + CONTINUATION_STYLE_ID + '"><w:name w:val="' + CONTINUATION_STYLE_NAME + '"/><w:uiPriority w:val="99"/><w:semiHidden/><w:pPr><w:widowControl w:val="0"/><w:snapToGrid w:val="0"/><w:spacing w:before="0" w:after="440" w:line="240" w:lineRule="auto"/><w:ind w:left="0" w:right="0" w:firstLine="0"/><w:tabs><w:tab w:val="clear" w:pos="4680"/></w:tabs></w:pPr><w:rPr><w:rFonts w:ascii="Calibri" w:hAnsi="Calibri" w:cs="Calibri" w:eastAsia="Calibri"/><w:sz w:val="16"/><w:szCs w:val="16"/></w:rPr></w:style>';
  var CONTINUATION_SENTINEL = '<w:p><w:pPr><w:pStyle w:val="' + CONTINUATION_STYLE_ID + '"/><w:spacing w:before="0" w:after="0" w:line="20" w:lineRule="exact"/><w:rPr><w:sz w:val="2"/><w:szCs w:val="2"/></w:rPr></w:pPr></w:p>';
  function stylesForContinuation(stylesXml) {
    let s = stylesForRange(stylesXml);
    if (!s.includes('w:styleId="' + CONTINUATION_STYLE_ID + '"')) s = s.replace("</w:styles>", CONTINUATION_STYLE_XML + "</w:styles>");
    return s;
  }
  function stylesForRange(stylesXml) {
    let s = stylesXml;
    s = s.replace(/<w:pPrDefault>[\s\S]*?<\/w:pPrDefault>/, '<w:pPrDefault><w:pPr><w:spacing w:after="160" w:line="259" w:lineRule="auto"/></w:pPr></w:pPrDefault>');
    s = s.replace(/<w:rPrDefault>[\s\S]*?<\/w:rPrDefault>/, '<w:rPrDefault><w:rPr><w:rFonts w:ascii="Times New Roman" w:hAnsi="Times New Roman" w:cs="Times New Roman"/><w:sz w:val="24"/><w:szCs w:val="24"/></w:rPr></w:rPrDefault>');
    if (!s.includes('w:styleId="' + LETTERHEAD_STYLE_ID + '"')) s = s.replace("</w:styles>", LETTERHEAD_STYLE_XML + "</w:styles>");
    return s;
  }
  function mapPart(ooxml, name, fn) {
    const open = ooxml.indexOf('pkg:name="' + name + '"');
    if (open < 0) return ooxml;
    const a = ooxml.indexOf("<pkg:xmlData>", open);
    const b = ooxml.indexOf("</pkg:xmlData>", a);
    if (a < 0 || b < 0) return ooxml;
    const from = a + "<pkg:xmlData>".length;
    return ooxml.slice(0, from) + fn(ooxml.slice(from, b)) + ooxml.slice(b);
  }
  function ooxmlForHeaderRange(ooxml, leftTwips) {
    let out = mapPart(ooxml, "/word/document.xml", (doc) => {
      const bodyAt = doc.indexOf("<w:body>");
      const sectAt = doc.lastIndexOf("<w:sectPr");
      if (bodyAt < 0) return doc;
      const stop = sectAt > bodyAt ? sectAt : doc.lastIndexOf("</w:body>");
      let inner = doc.slice(bodyAt + "<w:body>".length, stop);
      if (inner.includes(SENTINEL_PARAGRAPH)) return doc;
      inner = styleParagraphs(headerForLeftMargin(inner, leftTwips)) + SENTINEL_PARAGRAPH;
      return doc.slice(0, bodyAt + "<w:body>".length) + inner + doc.slice(stop);
    });
    out = mapPart(out, "/word/styles.xml", stylesForRange);
    return out;
  }
  function ooxmlForContinuationRange(ooxml, page) {
    let out = mapPart(ooxml, "/word/document.xml", (doc) => {
      const bodyAt = doc.indexOf("<w:body>");
      const sectAt = doc.lastIndexOf("<w:sectPr");
      if (bodyAt < 0) return doc;
      const stop = sectAt > bodyAt ? sectAt : doc.lastIndexOf("</w:body>");
      let inner = doc.slice(bodyAt + "<w:body>".length, stop);
      if (inner.includes(CONTINUATION_SENTINEL)) return doc;
      inner = styleParagraphs(continuationHeaderXml(inner, page), CONTINUATION_STYLE_ID) + CONTINUATION_SENTINEL;
      return doc.slice(0, bodyAt + "<w:body>".length) + inner + doc.slice(stop);
    });
    out = mapPart(out, "/word/styles.xml", stylesForContinuation);
    return out;
  }

  // src/addin/word.js
  var HEADER_DISTANCE_POINTS = 25.9;
  var LETTERHEAD_TAG = "KapadiaLaw.Letterhead";
  var EMPTY_HEADER_OOXML = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><pkg:package xmlns:pkg="http://schemas.microsoft.com/office/2006/xmlPackage"><pkg:part pkg:name="/_rels/.rels" pkg:contentType="application/vnd.openxmlformats-package.relationships+xml" pkg:padding="512"><pkg:xmlData><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships></pkg:xmlData></pkg:part><pkg:part pkg:name="/word/document.xml" pkg:contentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"><pkg:xmlData><w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body><w:p><w:pPr><w:pBdr><w:bottom w:val="none"/></w:pBdr><w:spacing w:before="0" w:after="0" w:line="240" w:lineRule="auto"/></w:pPr></w:p></w:body></w:document></pkg:xmlData></pkg:part><pkg:part pkg:name="/[Content_Types].xml" pkg:contentType="application/xml" pkg:padding="256"><pkg:xmlData><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types></pkg:xmlData></pkg:part></pkg:package>';
  var MAX_PEEK_BYTES = 20 * 1024 * 1024;
  var MAX_REPLACE_BYTES = 4 * 1024 * 1024 - 64 * 1024;
  function bytesToBase642(bytes) {
    let bin = "";
    const step = 32768;
    for (let i = 0; i < bytes.length; i += step) bin += String.fromCharCode(...bytes.subarray(i, i + step));
    return btoa(bin);
  }
  function base64ToBytes2(value) {
    const bin = atob(value);
    const out = new Uint8Array(bin.length);
    for (let i = 0; i < bin.length; i++) out[i] = bin.charCodeAt(i) & 255;
    return out;
  }
  function fileInsertOptions(req) {
    const options = {
      importTheme: true,
      importStyles: true,
      importParagraphSpacing: true,
      importPageColor: true,
      importChangeTrackingMode: true
    };
    if (req.isSetSupported("WordApi", "1.6")) {
      options.importCustomProperties = true;
      options.importCustomXmlParts = true;
    }
    if (req.isSetSupported("WordApi", "1.7")) options.importDifferentOddEvenPages = true;
    return options;
  }
  async function saveBeforeRead(Word2) {
    try {
      await Word2.run(async (context) => {
        if (typeof context.document.save !== "function") return;
        context.document.save();
        await context.sync();
      });
    } catch (error) {
      console.warn("Could not save before reading the letter.", error);
    }
  }
  async function trackChangesOn(Word2) {
    try {
      return await Word2.run(async (context) => {
        const doc = context.document;
        if (typeof doc.load !== "function") return false;
        doc.load("changeTrackingMode");
        await context.sync();
        return doc.changeTrackingMode === "TrackAll" || doc.changeTrackingMode === "TrackMineOnly";
      });
    } catch (error) {
      console.warn("Could not read track changes, so the document will not be replaced.", error);
      return true;
    }
  }
  async function logoFromPayload(payload2) {
    const entries = await readAllEntries(base64ToBytes2(payload2.base64));
    const logo = entries.find((e) => e.name === "word/media/kapadia_lh_logo1.png");
    if (!logo) throw new Error("Letterhead logo is missing from the payload.");
    return logo.data;
  }
  function headerType(Word2, kind) {
    const types = Word2.HeaderFooterType;
    if (kind === "FirstPage") return types.firstPage;
    if (kind === "Primary") return types.primary;
    throw new Error("Unknown header " + kind);
  }
  function normalizeSlice(data) {
    if (data == null) return new Uint8Array();
    if (typeof data === "string") {
      const bin = atob(data);
      const out = new Uint8Array(bin.length);
      for (let i = 0; i < bin.length; i++) out[i] = bin.charCodeAt(i) & 255;
      return out;
    }
    if (data instanceof ArrayBuffer) return new Uint8Array(data);
    if (ArrayBuffer.isView(data)) return new Uint8Array(data.buffer, data.byteOffset, data.byteLength);
    if (Array.isArray(data)) return Uint8Array.from(data);
    return Uint8Array.from(data);
  }
  function readCompressedDocument(Office2) {
    const Async = Office2.AsyncResultStatus;
    return new Promise((resolve, reject) => {
      Office2.context.document.getFileAsync(
        Office2.FileType.Compressed,
        { sliceSize: 65536 },
        (result) => {
          if (result.status !== Async.Succeeded) {
            reject(result.error || new Error("Could not read the document package."));
            return;
          }
          const file = result.value;
          const slices = new Array(file.sliceCount);
          let index = 0;
          const finish = (error, bytes) => {
            file.closeAsync(() => {
              if (error) reject(error);
              else resolve(bytes);
            });
          };
          const next = () => {
            if (index >= file.sliceCount) {
              let length = 0;
              const parts = slices.map(normalizeSlice);
              for (const part of parts) length += part.length;
              const out = new Uint8Array(length);
              let offset = 0;
              for (const part of parts) {
                out.set(part, offset);
                offset += part.length;
              }
              finish(null, out);
              return;
            }
            file.getSliceAsync(index, (sliceResult) => {
              if (sliceResult.status !== Async.Succeeded) {
                finish(sliceResult.error || new Error("Could not read a document slice."));
                return;
              }
              slices[index] = sliceResult.value.data;
              index += 1;
              next();
            });
          };
          next();
        }
      );
    });
  }
  function tagControl(control, Word2) {
    control.tag = LETTERHEAD_TAG;
    control.title = "Kapadia Law letterhead";
    const appearance = Word2.ContentControlAppearance;
    control.appearance = appearance && appearance.hidden ? appearance.hidden : "Hidden";
  }
  async function placeBodyLetterhead(Word2, payload2, method) {
    payload2 = await layoutBodyForWeb(payload2);
    await Word2.run(async (context) => {
      const existing = context.document.contentControls.getByTag(LETTERHEAD_TAG);
      existing.load("items");
      await context.sync();
      const previous = existing.items.slice();
      const body = context.document.body;
      const inserted = method === "ooxml" ? body.insertOoxml(payload2.ooxml, Word2.InsertLocation.start) : body.insertFileFromBase64(payload2.base64, Word2.InsertLocation.start);
      const control = inserted.insertContentControl();
      tagControl(control, Word2);
      for (const old of previous) old.delete(false);
      await context.sync();
    });
  }
  async function tidyHeaderTail(Word2, type, styleName = LETTERHEAD_STYLE_NAME) {
    try {
      await Word2.run(async (context) => {
        const last = context.document.sections.getFirst().getHeader(type).paragraphs.getLast();
        last.load("text");
        await context.sync();
        if ((last.text || "").trim() !== "") return;
        try {
          last.style = styleName;
          await context.sync();
        } catch (error) {
          console.warn("Letterhead style was not applied to the last header paragraph.", error);
        }
        last.spaceBefore = 0;
        last.spaceAfter = 0;
        last.lineSpacing = 1;
        last.font.size = 1;
        await context.sync();
      });
    } catch (error) {
      console.warn("Could not tidy the last header paragraph.", error);
    }
  }
  function createSession({ Word: Word2, Office: Office2 }) {
    return {
      async tryEnableDifferentFirstPage() {
        try {
          await Word2.run(async (context) => {
            const section = context.document.sections.getFirst();
            section.pageSetup.differentFirstPageHeaderFooter = true;
            await context.sync();
          });
        } catch (error) {
          console.warn("Different first page is not available in this Word.", error);
          return false;
        }
        try {
          await Word2.run(async (context) => {
            const section = context.document.sections.getFirst();
            section.pageSetup.headerDistance = HEADER_DISTANCE_POINTS;
            await context.sync();
          });
        } catch (error) {
          console.warn("Header distance was left as the document already had it.", error);
        }
        return true;
      },
      /**
       * true when the first section's header distance reads back as the
       * template's 0.36 in, false when it reads back as something else, null
       * when Word cannot report it (Word on the web). The 12/16 web check saved
       * header="720" after the add-in had written 25.9 pt.
       */
      async headerDistanceIsTemplate() {
        try {
          return await Word2.run(async (context) => {
            const setup = context.document.sections.getFirst().pageSetup;
            setup.load("headerDistance");
            await context.sync();
            const value = Number(setup.headerDistance);
            if (!Number.isFinite(value)) return null;
            return Math.abs(value - HEADER_DISTANCE_POINTS) < 0.6;
          });
        } catch (error) {
          console.warn("Could not read the header distance.", error);
          return null;
        }
      },
      /** Page width and side margins of the first section, in twips. */
      async firstSectionPageTwips() {
        try {
          const box = await Word2.run(async (context) => {
            const setup = context.document.sections.getFirst().pageSetup;
            setup.load("pageWidth,leftMargin,rightMargin");
            await context.sync();
            return {
              pageWidth: Number(setup.pageWidth),
              left: Number(setup.leftMargin),
              right: Number(setup.rightMargin)
            };
          });
          const twips = (points) => Number.isFinite(points) && points > 0 ? Math.round(points * 20) : NaN;
          const page = { pageWidth: twips(box.pageWidth), left: twips(box.left), right: twips(box.right) };
          if ([page.pageWidth, page.left, page.right].every(Number.isFinite)) return page;
        } catch (error) {
        }
        try {
          if (!Office2.context.document.getFileAsync || !Office2.FileType) return { pageWidth: NaN, left: NaN, right: NaN };
          const bytes = await readCompressedDocument(Office2);
          if (!bytes || bytes.byteLength === 0 || bytes.byteLength > MAX_PEEK_BYTES) return { pageWidth: NaN, left: NaN, right: NaN };
          const entries = await readAllEntries(bytes);
          const doc = entries.find((entry) => entry.name === "word/document.xml");
          return doc ? firstSectionPageBox(new TextDecoder().decode(doc.data)) : { pageWidth: NaN, left: NaN, right: NaN };
        } catch (error) {
          console.warn("Could not read the page size.", error);
          return { pageWidth: NaN, left: NaN, right: NaN };
        }
      },
      /** Left margin of the first section in twips, or NaN. */
      async firstSectionLeftMarginTwips() {
        try {
          const points = await Word2.run(async (context) => {
            const setup = context.document.sections.getFirst().pageSetup;
            setup.load("leftMargin");
            await context.sync();
            return Number(setup.leftMargin);
          });
          if (Number.isFinite(points) && points > 0) return Math.round(points * 20);
        } catch (error) {
        }
        try {
          if (!Office2.context.document.getFileAsync || !Office2.FileType) return NaN;
          const bytes = await readCompressedDocument(Office2);
          if (!bytes || bytes.byteLength === 0 || bytes.byteLength > MAX_PEEK_BYTES) return NaN;
          const entries = await readAllEntries(bytes);
          const doc = entries.find((entry) => entry.name === "word/document.xml");
          return doc ? firstSectionLeftMargin(new TextDecoder().decode(doc.data)) : NaN;
        } catch (error) {
          console.warn("Could not read the left margin.", error);
          return NaN;
        }
      },
      async peekDifferentFirstPage() {
        try {
          if (!Office2.context.document.getFileAsync || !Office2.FileType) return null;
          const bytes = await readCompressedDocument(Office2);
          if (!bytes || bytes.byteLength === 0 || bytes.byteLength > MAX_PEEK_BYTES) return null;
          return await firstSectionHasTitlePg(bytes);
        } catch (error) {
          console.warn("Could not check Different First Page.", error);
          return null;
        }
      },
      /**
       * Word for the web: put the letterhead in a real first-page header.
       * Reads the open document, adds titlePg and a first-page header at 518 twips
       * (including when Different First Page is already on at some other
       * distance), and puts that copy back with Document.insertFileFromBase64
       * Replace. Styles and paragraph spacing are imported; Microsoft drops
       * them otherwise. Document settings are not preserved by that API, and
       * there is no option for comments, notes, or revisions, so those letters
       * are left untouched. Returns false when Replace cannot be done safely.
       */
      async installFirstPageLetterhead(payload2) {
        try {
          const req = Office2.context && Office2.context.requirements;
          if (!req || !req.isSetSupported("WordApi", "1.5")) return false;
          if (!payload2.header || !Office2.context.document.getFileAsync || !Office2.FileType) return false;
          if (await trackChangesOn(Word2)) {
            console.warn("Track changes is on, so the letterhead stays in the body.");
            return false;
          }
          await saveBeforeRead(Word2);
          const current = await readCompressedDocument(Office2);
          if (!current || current.byteLength === 0 || current.byteLength > MAX_REPLACE_BYTES) return false;
          const entries = await readAllEntries(current);
          const blocked = replaceBlockedReason(entries);
          if (blocked) {
            console.warn("The letter has " + blocked + ", so it will not be replaced.");
            return false;
          }
          if (!req.isSetSupported("WordApi", "1.6") && entries.some((entry) => entry.name.startsWith("customXml/"))) {
            console.warn("Custom XML cannot be imported in this Word, so the letter will not be replaced.");
            return false;
          }
          const logo = await logoFromPayload(payload2);
          const options = fileInsertOptions(req);
          for (const withoutLinks of [false, true]) {
            const next = await addFirstPageLetterhead(current, payload2.header, logo, {
              withoutLinks,
              continuationXml: payload2.continuation && payload2.continuation.xml
            });
            if (next.byteLength > MAX_REPLACE_BYTES) return false;
            try {
              await Word2.run(async (context) => {
                context.document.insertFileFromBase64(bytesToBase642(next), Word2.InsertLocation.replace, options);
                await context.sync();
              });
              return true;
            } catch (error) {
              console.warn(withoutLinks ? "Replace with the letterhead header failed." : "Replace failed; retrying without e-mail links.", error);
            }
          }
          return false;
        } catch (error) {
          console.warn("Could not place the letterhead in the first-page header.", error);
          return false;
        }
      },
      async replaceHeader(kind, payload2, options = {}) {
        const type = headerType(Word2, kind);
        const continuation = options.continuation === true;
        try {
          const ooxml = continuation ? ooxmlForContinuationRange(payload2.ooxml, options.page) : ooxmlForHeaderRange(payload2.ooxml, Number(options.leftTwips));
          await Word2.run(async (context) => {
            const header = context.document.sections.getFirst().getHeader(type);
            header.getRange().insertOoxml(ooxml, Word2.InsertLocation.replace);
            await context.sync();
          });
          await tidyHeaderTail(Word2, type, continuation ? CONTINUATION_STYLE_NAME : LETTERHEAD_STYLE_NAME);
          return;
        } catch (error) {
          console.warn("insertOoxml did not apply the letterhead; trying the docx package.", error);
        }
        if (continuation && payload2.xml) {
          const xml = continuationHeaderXml(payload2.xml, options.page);
          const bytes = await continuationInsertBytes(xml);
          await Word2.run(async (context) => {
            const header = context.document.sections.getFirst().getHeader(type);
            header.getRange().insertFileFromBase64(bytesToBase642(bytes), Word2.InsertLocation.replace);
            await context.sync();
          });
          return;
        }
        await Word2.run(async (context) => {
          const header = context.document.sections.getFirst().getHeader(type);
          header.getRange().insertFileFromBase64(payload2.base64, Word2.InsertLocation.replace);
          await context.sync();
        });
      },
      async headerText(kind) {
        const type = headerType(Word2, kind);
        return Word2.run(async (context) => {
          const range = context.document.sections.getFirst().getHeader(type).getRange();
          range.load("text");
          await context.sync();
          return range.text || "";
        });
      },
      async clearHeader(kind) {
        const type = headerType(Word2, kind);
        try {
          await Word2.run(async (context) => {
            const header = context.document.sections.getFirst().getHeader(type);
            header.getRange().insertOoxml(EMPTY_HEADER_OOXML, Word2.InsertLocation.replace);
            await context.sync();
          });
          return;
        } catch (error) {
          console.warn("Could not replace the header with an empty paragraph.", error);
        }
        await Word2.run(async (context) => {
          context.document.sections.getFirst().getHeader(type).clear();
          await context.sync();
        });
      },
      async upsertBodyLetterhead(payload2) {
        try {
          await placeBodyLetterhead(Word2, payload2, "ooxml");
          return;
        } catch (error) {
          console.warn("Flat OPC was not inserted at the top of the letter.", error);
        }
        await placeBodyLetterhead(Word2, payload2, "base64");
      },
      async removeBodyLetterhead() {
        return Word2.run(async (context) => {
          const controls = context.document.contentControls.getByTag(LETTERHEAD_TAG);
          controls.load("items");
          await context.sync();
          const found = controls.items.slice();
          for (const control of found) control.delete(false);
          if (found.length) await context.sync();
          return found.length > 0;
        });
      }
    };
  }

  // src/generated/payload.js
  var payload = { "ooxml": '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<pkg:package xmlns:pkg="http://schemas.microsoft.com/office/2006/xmlPackage">\n<pkg:part pkg:name="/_rels/.rels" pkg:contentType="application/vnd.openxmlformats-package.relationships+xml" pkg:padding="512"><pkg:xmlData>\n<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">\n  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>\n</Relationships>\n</pkg:xmlData></pkg:part>\n<pkg:part pkg:name="/word/_rels/document.xml.rels" pkg:contentType="application/vnd.openxmlformats-package.relationships+xml" pkg:padding="256"><pkg:xmlData>\n<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">\n  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/kapadia_lh_logo1.png"/>\n  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink" Target="mailto:tejas@kapadialaw.com" TargetMode="External"/>\n  <Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink" Target="mailto:michelle@kapadialaw.com" TargetMode="External"/>\n  <Relationship Id="rId4" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>\n  <Relationship Id="rId5" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/fontTable" Target="fontTable.xml"/>\n  <Relationship Id="rId6" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/settings" Target="settings.xml"/>\n</Relationships>\n</pkg:xmlData></pkg:part>\n<pkg:part pkg:name="/word/document.xml" pkg:contentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"><pkg:xmlData>\n<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture">\n  <w:body>\n<w:tbl><w:tblPr><w:tblW w:type="dxa" w:w="9706"/><w:jc w:val="center"/><w:tblInd w:w="0" w:type="dxa"/><w:tblBorders><w:top w:val="nil"/><w:left w:val="nil"/><w:bottom w:val="nil"/><w:right w:val="nil"/><w:insideH w:val="nil"/><w:insideV w:val="nil"/></w:tblBorders><w:tblLayout w:type="fixed"/><w:tblCellMar><w:top w:w="0" w:type="dxa"/><w:left w:w="0" w:type="dxa"/><w:bottom w:w="0" w:type="dxa"/><w:right w:w="0" w:type="dxa"/></w:tblCellMar><w:tblLook w:firstColumn="1" w:firstRow="1" w:lastColumn="0" w:lastRow="0" w:noHBand="0" w:noVBand="1" w:val="04A0"/></w:tblPr><w:tblGrid><w:gridCol w:w="1269"/><w:gridCol w:w="4629"/><w:gridCol w:w="3807"/></w:tblGrid><w:tr><w:tc><w:tcPr><w:tcW w:type="dxa" w:w="1269"/><w:vAlign w:val="bottom"/></w:tcPr><w:p><w:pPr><w:keepNext w:val="0"/><w:widowControl w:val="0"/><w:snapToGrid w:val="0"/><w:spacing w:before="0" w:after="0" w:line="240" w:lineRule="auto"/><w:ind w:left="0" w:right="0" w:firstLine="0"/><w:contextualSpacing w:val="0"/><w:jc w:val="left"/><w:rPr><w:sz w:val="2"/><w:szCs w:val="2"/></w:rPr></w:pPr><w:r><w:drawing><wp:inline xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture"><wp:extent cx="577596" cy="548640"/><wp:docPr id="9101" name="Kapadia logo"/><wp:cNvGraphicFramePr><a:graphicFrameLocks noChangeAspect="1"/></wp:cNvGraphicFramePr><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:pic><pic:nvPicPr><pic:cNvPr id="0" name="kapadia-mark-1-scales-navy-600dpi.png"/><pic:cNvPicPr/></pic:nvPicPr><pic:blipFill><a:blip r:embed="rId1"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill><pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="577596" cy="548640"/></a:xfrm><a:prstGeom prst="rect"/></pic:spPr></pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing></w:r></w:p></w:tc><w:tc><w:tcPr><w:tcW w:type="dxa" w:w="4629"/><w:vAlign w:val="bottom"/></w:tcPr><w:p><w:pPr><w:keepNext w:val="0"/><w:widowControl w:val="0"/><w:snapToGrid w:val="0"/><w:spacing w:before="0" w:after="0" w:line="240" w:lineRule="auto"/><w:ind w:left="0" w:right="0" w:firstLine="0"/><w:contextualSpacing w:val="0"/><w:jc w:val="left"/><w:rPr><w:rFonts w:ascii="Calibri" w:hAnsi="Calibri" w:cs="Calibri" w:eastAsia="Calibri"/><w:sz w:val="17"/><w:szCs w:val="17"/></w:rPr></w:pPr><w:r><w:rPr><w:rFonts w:ascii="Calibri" w:hAnsi="Calibri" w:cs="Calibri" w:eastAsia="Calibri"/><w:b w:val="0"/><w:i w:val="0"/><w:color w:val="1F2A44"/><w:spacing w:val="40"/><w:sz w:val="17"/><w:szCs w:val="17"/></w:rPr><w:t>LAW OFFICES OF</w:t></w:r></w:p><w:p><w:pPr><w:keepNext w:val="0"/><w:widowControl w:val="0"/><w:snapToGrid w:val="0"/><w:spacing w:before="20" w:after="0" w:line="240" w:lineRule="auto"/><w:ind w:left="0" w:right="0" w:firstLine="0"/><w:contextualSpacing w:val="0"/><w:jc w:val="left"/><w:rPr><w:rFonts w:ascii="Times New Roman" w:hAnsi="Times New Roman" w:cs="Times New Roman" w:eastAsia="Times New Roman"/><w:sz w:val="38"/><w:szCs w:val="38"/></w:rPr></w:pPr><w:r><w:rPr><w:rFonts w:ascii="Times New Roman" w:hAnsi="Times New Roman" w:cs="Times New Roman" w:eastAsia="Times New Roman"/><w:b/><w:i w:val="0"/><w:color w:val="1F2A44"/><w:spacing w:val="10"/><w:sz w:val="38"/><w:szCs w:val="38"/></w:rPr><w:t>TEJAS S. KAPADIA PC</w:t></w:r></w:p></w:tc><w:tc><w:tcPr><w:tcW w:type="dxa" w:w="3808"/><w:vAlign w:val="bottom"/></w:tcPr><w:p><w:pPr><w:keepNext w:val="0"/><w:widowControl w:val="0"/><w:snapToGrid w:val="0"/><w:spacing w:before="0" w:after="0" w:line="240" w:lineRule="auto"/><w:ind w:left="0" w:right="0" w:firstLine="0"/><w:contextualSpacing w:val="0"/><w:jc w:val="right"/><w:rPr><w:rFonts w:ascii="Calibri" w:hAnsi="Calibri" w:cs="Calibri" w:eastAsia="Calibri"/><w:sz w:val="17"/><w:szCs w:val="17"/></w:rPr></w:pPr><w:r><w:rPr><w:rFonts w:ascii="Calibri" w:hAnsi="Calibri" w:cs="Calibri" w:eastAsia="Calibri"/><w:b w:val="0"/><w:i w:val="0"/><w:color w:val="404040"/><w:sz w:val="17"/><w:szCs w:val="17"/></w:rPr><w:t>29 Walter Hammond Place, Waldwick, NJ 07463</w:t></w:r></w:p><w:p><w:pPr><w:keepNext w:val="0"/><w:widowControl w:val="0"/><w:snapToGrid w:val="0"/><w:spacing w:before="20" w:after="0" w:line="240" w:lineRule="auto"/><w:ind w:left="0" w:right="0" w:firstLine="0"/><w:contextualSpacing w:val="0"/><w:jc w:val="right"/><w:rPr><w:rFonts w:ascii="Calibri" w:hAnsi="Calibri" w:cs="Calibri" w:eastAsia="Calibri"/><w:sz w:val="17"/><w:szCs w:val="17"/></w:rPr></w:pPr><w:r><w:rPr><w:rFonts w:ascii="Calibri" w:hAnsi="Calibri" w:cs="Calibri" w:eastAsia="Calibri"/><w:b/><w:i w:val="0"/><w:color w:val="1F2A44"/><w:sz w:val="17"/><w:szCs w:val="17"/></w:rPr><w:t xml:space="preserve">T  </w:t></w:r><w:r><w:rPr><w:rFonts w:ascii="Calibri" w:hAnsi="Calibri" w:cs="Calibri" w:eastAsia="Calibri"/><w:b w:val="0"/><w:i w:val="0"/><w:color w:val="404040"/><w:sz w:val="17"/><w:szCs w:val="17"/></w:rPr><w:t>(201) 632-1529</w:t></w:r></w:p><w:p><w:pPr><w:keepNext w:val="0"/><w:widowControl w:val="0"/><w:snapToGrid w:val="0"/><w:spacing w:before="20" w:after="0" w:line="240" w:lineRule="auto"/><w:ind w:left="0" w:right="0" w:firstLine="0"/><w:contextualSpacing w:val="0"/><w:jc w:val="right"/><w:rPr><w:rFonts w:ascii="Calibri" w:hAnsi="Calibri" w:cs="Calibri" w:eastAsia="Calibri"/><w:sz w:val="17"/><w:szCs w:val="17"/></w:rPr></w:pPr><w:r><w:rPr><w:rFonts w:ascii="Calibri" w:hAnsi="Calibri" w:cs="Calibri" w:eastAsia="Calibri"/><w:b/><w:i w:val="0"/><w:color w:val="1F2A44"/><w:sz w:val="17"/><w:szCs w:val="17"/></w:rPr><w:t xml:space="preserve">F  </w:t></w:r><w:r><w:rPr><w:rFonts w:ascii="Calibri" w:hAnsi="Calibri" w:cs="Calibri" w:eastAsia="Calibri"/><w:b w:val="0"/><w:i w:val="0"/><w:color w:val="404040"/><w:sz w:val="17"/><w:szCs w:val="17"/></w:rPr><w:t>(201) 447-2922</w:t></w:r></w:p><w:p><w:pPr><w:keepNext w:val="0"/><w:widowControl w:val="0"/><w:snapToGrid w:val="0"/><w:spacing w:before="20" w:after="0" w:line="240" w:lineRule="auto"/><w:ind w:left="0" w:right="0" w:firstLine="0"/><w:contextualSpacing w:val="0"/><w:jc w:val="right"/><w:rPr><w:rFonts w:ascii="Calibri" w:hAnsi="Calibri" w:cs="Calibri" w:eastAsia="Calibri"/><w:sz w:val="17"/><w:szCs w:val="17"/></w:rPr></w:pPr><w:hyperlink r:id="rId2"><w:r><w:rPr><w:rFonts w:ascii="Calibri" w:hAnsi="Calibri" w:cs="Calibri" w:eastAsia="Calibri"/><w:color w:val="404040"/><w:sz w:val="17"/><w:szCs w:val="17"/><w:u w:val="none"/></w:rPr><w:t xml:space="preserve">tejas@kapadialaw.com</w:t></w:r></w:hyperlink></w:p><w:p><w:pPr><w:keepNext w:val="0"/><w:widowControl w:val="0"/><w:snapToGrid w:val="0"/><w:spacing w:before="20" w:after="0" w:line="240" w:lineRule="auto"/><w:ind w:left="0" w:right="0" w:firstLine="0"/><w:contextualSpacing w:val="0"/><w:jc w:val="right"/><w:rPr><w:rFonts w:ascii="Calibri" w:hAnsi="Calibri" w:cs="Calibri" w:eastAsia="Calibri"/><w:sz w:val="17"/><w:szCs w:val="17"/></w:rPr></w:pPr><w:hyperlink r:id="rId3"><w:r><w:rPr><w:rFonts w:ascii="Calibri" w:hAnsi="Calibri" w:cs="Calibri" w:eastAsia="Calibri"/><w:color w:val="404040"/><w:sz w:val="17"/><w:szCs w:val="17"/><w:u w:val="none"/></w:rPr><w:t xml:space="preserve">michelle@kapadialaw.com</w:t></w:r></w:hyperlink></w:p></w:tc></w:tr></w:tbl><w:p><w:pPr><w:keepNext w:val="0"/><w:widowControl w:val="0"/><w:pBdr><w:top w:val="single" w:sz="6" w:space="5" w:color="1F2A44"/></w:pBdr><w:tabs><w:tab w:pos="9346" w:val="right"/></w:tabs><w:snapToGrid w:val="0"/><w:spacing w:before="100" w:after="0" w:line="240" w:lineRule="auto"/><w:ind w:left="0" w:right="0" w:firstLine="0"/><w:contextualSpacing w:val="0"/><w:jc w:val="left"/><w:rPr><w:rFonts w:ascii="Calibri" w:hAnsi="Calibri" w:cs="Calibri" w:eastAsia="Calibri"/><w:sz w:val="18"/><w:szCs w:val="18"/></w:rPr></w:pPr><w:r><w:rPr><w:rFonts w:ascii="Calibri" w:hAnsi="Calibri" w:cs="Calibri" w:eastAsia="Calibri"/><w:b w:val="0"/><w:i w:val="0"/><w:color w:val="404040"/><w:sz w:val="18"/><w:szCs w:val="18"/></w:rPr><w:t>Tejas S. Kapadia</w:t></w:r><w:r><w:rPr><w:rFonts w:ascii="Calibri" w:hAnsi="Calibri" w:cs="Calibri" w:eastAsia="Calibri"/><w:b w:val="0"/><w:i w:val="0"/><w:color w:val="404040"/><w:sz w:val="18"/><w:szCs w:val="18"/><w:vertAlign w:val="superscript"/></w:rPr><w:t>*</w:t></w:r><w:r><w:rPr><w:color w:val="404040"/><w:sz w:val="18"/><w:szCs w:val="18"/><w:vertAlign w:val="superscript"/></w:rPr><w:sym w:font="Wingdings" w:char="F074"/></w:r><w:r><w:rPr><w:rFonts w:ascii="Calibri" w:hAnsi="Calibri" w:cs="Calibri" w:eastAsia="Calibri"/><w:b w:val="0"/><w:i w:val="0"/><w:sz w:val="18"/><w:szCs w:val="18"/></w:rPr><w:tab/></w:r><w:r><w:rPr><w:rFonts w:ascii="Calibri" w:hAnsi="Calibri" w:cs="Calibri" w:eastAsia="Calibri"/><w:b w:val="0"/><w:i w:val="0"/><w:color w:val="404040"/><w:sz w:val="18"/><w:szCs w:val="18"/><w:vertAlign w:val="superscript"/></w:rPr><w:t>*</w:t></w:r><w:r><w:rPr><w:rFonts w:ascii="Calibri" w:hAnsi="Calibri" w:cs="Calibri" w:eastAsia="Calibri"/><w:b w:val="0"/><w:i w:val="0"/><w:color w:val="404040"/><w:sz w:val="18"/><w:szCs w:val="18"/></w:rPr><w:t>Licensed in NJ, NY &amp; NJ Federal Bar</w:t></w:r></w:p><w:p><w:pPr><w:keepNext w:val="0"/><w:widowControl w:val="0"/><w:tabs><w:tab w:pos="9346" w:val="right"/></w:tabs><w:snapToGrid w:val="0"/><w:spacing w:before="0" w:after="440" w:line="240" w:lineRule="auto"/><w:ind w:left="0" w:right="0" w:firstLine="0"/><w:contextualSpacing w:val="0"/><w:jc w:val="left"/><w:rPr><w:rFonts w:ascii="Calibri" w:hAnsi="Calibri" w:cs="Calibri" w:eastAsia="Calibri"/><w:sz w:val="18"/><w:szCs w:val="18"/></w:rPr></w:pPr><w:r><w:rPr><w:rFonts w:ascii="Calibri" w:hAnsi="Calibri" w:cs="Calibri" w:eastAsia="Calibri"/><w:b w:val="0"/><w:i w:val="0"/><w:color w:val="404040"/><w:sz w:val="18"/><w:szCs w:val="18"/></w:rPr><w:t>Michelle A. Ali</w:t></w:r><w:r><w:rPr><w:rFonts w:ascii="Calibri" w:hAnsi="Calibri" w:cs="Calibri" w:eastAsia="Calibri"/><w:b w:val="0"/><w:i w:val="0"/><w:color w:val="404040"/><w:sz w:val="18"/><w:szCs w:val="18"/><w:vertAlign w:val="superscript"/></w:rPr><w:t>*</w:t></w:r><w:r><w:rPr><w:rFonts w:ascii="Calibri" w:hAnsi="Calibri" w:cs="Calibri" w:eastAsia="Calibri"/><w:b w:val="0"/><w:i w:val="0"/><w:sz w:val="18"/><w:szCs w:val="18"/></w:rPr><w:tab/></w:r><w:r><w:rPr><w:color w:val="404040"/><w:sz w:val="18"/><w:szCs w:val="18"/><w:vertAlign w:val="superscript"/></w:rPr><w:sym w:font="Wingdings" w:char="F074"/></w:r><w:r><w:rPr><w:rFonts w:ascii="Calibri" w:hAnsi="Calibri" w:cs="Calibri" w:eastAsia="Calibri"/><w:b w:val="0"/><w:i w:val="0"/><w:color w:val="404040"/><w:sz w:val="18"/><w:szCs w:val="18"/></w:rPr><w:t>Enrolled Agent with the IRS</w:t></w:r></w:p>\n    <w:sectPr>\n      <w:pgSz w:w="12240" w:h="15840" w:orient="portrait"/>\n      <w:pgMar w:top="1094" w:right="1267" w:bottom="1008" w:left="1267" w:header="518" w:footer="490" w:gutter="0"/>\n    </w:sectPr>\n  </w:body>\n</w:document>\n</pkg:xmlData></pkg:part>\n<pkg:part pkg:name="/word/styles.xml" pkg:contentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"><pkg:xmlData>\n<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">\n  <w:docDefaults>\n    <w:rPrDefault>\n      <w:rPr>\n        <w:rFonts w:ascii="Calibri" w:hAnsi="Calibri" w:cs="Calibri"/>\n        <w:sz w:val="22"/>\n        <w:szCs w:val="22"/>\n      </w:rPr>\n    </w:rPrDefault>\n    <w:pPrDefault>\n      <w:pPr>\n        <w:spacing w:after="0" w:line="240" w:lineRule="auto"/>\n      </w:pPr>\n    </w:pPrDefault>\n  </w:docDefaults>\n  <w:style w:type="paragraph" w:default="1" w:styleId="Normal">\n    <w:name w:val="Normal"/>\n    <w:qFormat/>\n  </w:style>\n  <w:style w:type="character" w:styleId="Hyperlink">\n    <w:name w:val="Hyperlink"/>\n    <w:rPr>\n      <w:color w:val="404040"/>\n      <w:u w:val="none"/>\n    </w:rPr>\n  </w:style>\n</w:styles>\n</pkg:xmlData></pkg:part>\n<pkg:part pkg:name="/word/fontTable.xml" pkg:contentType="application/vnd.openxmlformats-officedocument.wordprocessingml.fontTable+xml"><pkg:xmlData>\n<w:fonts xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">\n  <w:font w:name="Calibri"><w:charset w:val="00"/><w:family w:val="swiss"/><w:pitch w:val="variable"/></w:font>\n  <w:font w:name="Times New Roman"><w:charset w:val="00"/><w:family w:val="roman"/><w:pitch w:val="variable"/></w:font>\n  <w:font w:name="Wingdings"><w:charset w:val="02"/><w:family w:val="auto"/><w:pitch w:val="variable"/></w:font>\n</w:fonts>\n</pkg:xmlData></pkg:part>\n<pkg:part pkg:name="/word/settings.xml" pkg:contentType="application/vnd.openxmlformats-officedocument.wordprocessingml.settings+xml"><pkg:xmlData>\n<w:settings xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">\n  <w:compat>\n    <w:compatSetting w:name="compatibilityMode" w:uri="http://schemas.microsoft.com/office/word" w:val="15"/>\n  </w:compat>\n</w:settings>\n</pkg:xmlData></pkg:part>\n<pkg:part pkg:name="/word/media/kapadia_lh_logo1.png" pkg:contentType="image/png" pkg:compression="store"><pkg:binaryData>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</pkg:binaryData></pkg:part>\n<pkg:part pkg:name="/[Content_Types].xml" pkg:contentType="application/xml" pkg:padding="256"><pkg:xmlData>\n<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">\n  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>\n  <Default Extension="png" ContentType="image/png"/>\n  <Default Extension="xml" ContentType="application/xml"/>\n  <Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>\n  <Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/>\n  <Override PartName="/word/fontTable.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.fontTable+xml"/>\n  <Override PartName="/word/settings.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.settings+xml"/>\n</Types>\n</pkg:xmlData></pkg:part>\n</pkg:package>\n', "base64": "UEsDBBQAAAAIAAAAj13pSyXsJQEAAH4DAAATAAAAW0NvbnRlbnRfVHlwZXNdLnhtbLWTy07DMBBF9/0Ky9uqcWGBEEraBY8lsCgfYJxJYmHPWJ5pSP8epS1Fqijqomznce7xSC6XQwyqh8yesNJXxVwrQEe1x7bSb6un2a1WLBZrGwih0htgvVxMytUmAashBuRKdyLpzhh2HUTLBSXAIYaGcrTCBeXWJOs+bAvmej6/MY5QAGUmI0MvJkqVD9DYdRD1OAjgziVDYK3ud7NjXKVtSsE7K57Q9FgfBc32IUWGsJ3hzieeDjFocyokYXuU4ePoOdZPLo3E02I/eS895OxrUK82y7ONUGnzSbk2Nbl1BJTib9IvT6Sm8Q4O+yMtZXLA7LGNoTh0ovU4PUOFZROALy+y455j0BDKyr4HuLzEAX3WJUDEY/sft9iTvy1Ks/09i8kXUEsDBBQAAAAIAAAAj11AoFMJtwAAAC8BAAALAAAAX3JlbHMvLnJlbHONz7FOxDAQBNA+X7Ha/uIcBUIozjUnpGtR+ADL3iQW9q7l9UHu72koOERBOxq90YynPSf4oKpR2OKxHxCIvYTIq8W3+eXwhKDNcXBJmCzeSPE0deMrJdeisG6xKOw5sVrcWivPxqjfKDvtpRDvOS1Ss2vaS11Ncf7drWQehuHR1J8GTh3AHQuXYLFewhFhvhX6Dy/LEj2dxV8zcftj5VcDYXZ1pWbxU2ow4Tvu95zQTN1o7m5O3RdQSwMEFAAAAAgAAACPXY+qccVEBgAAHSwAABEAAAB3b3JkL2RvY3VtZW50LnhtbO1abW/bNhD+3l9B8MOwDXUkO45ftCqd69Rt2jQNkqzBPtLU2eZCkQRJW3Z//UBK8muS1s2aJYFhwCbvpOPd8bmHFqlXr6cpRxPQhkkR4+peiBEIKhMmhjH+67JXaWFkLBEJ4VJAjGdg8OvDF6+yKJF0nIKwaJpyYaIsxiNrVRQEho4gJWZPKhDTlA+kTok1e1IPg0zqRGlJwRgmhikPamHYCFLCBC7M6O8xIwcDRuGocCA3ooETy6QwI6ZMaS1T32Mu0SRbcmfVyaNcWVokP2BwOT7F6A9YUIzasQZ8+AKhV1nUl8nMz4Ht88P850wXjSuURXamIMbJlGCUuYlpN8MGDtwF/1CURRPCY0xBWNC51Pb5sUjya0O8YqDUv5E6AW18T6rSiGA8v4LDwG4I+9JamW6INRuONi9mwrAE3t8i/7ImDzac6vMTMpNjO/d+wKaQzP3vAuefiF74f0uoRSC3aOcR3aIvQ7tRHWw40ucnUl6jLBowbWxX8nHqihCXknOZFV1OFvqwFHi17wn5/g0Rybz3Je/5W33awnonXPgwB8s7zRLXHGqWdCXPPa/WGu08nBVxvVG7SbzfCpsLy6VBm49A8+9iPHoTNhejTTqcDUXpcZ7q0nJhQvmvvH0NoE5hOkdSmFvJWCKzrhRWew+XVUYQdSmdi+sKRSgTQ5RFfRhIDUUeycCCLvPNHPvV6vPO+ZhDjMnYyhKnzqqDT3GHx0LR9rN54k0UQ1IpLEztmPCL+eDLLi0K1Zks0JUHbr6Wqlrh/teuWREFxbXBPFn+qyCVw1eZiphwQTwOUnP+wNS6tYROY3zQbB60GxjRWYwP6q1GPU+JcivOmUYsiXG7GlYxEiSFGH8kiiSMIC6HsriQnk7eaaJGjPY0ScGlgETDJcmJpNcGCdkdETGEjlFArSsXn7u7719qHhFL0Fize8WuGHX5yxticsY81F2Hnk6KcMMy1us81kpK9HWlWjGUcDAVQSazSiMME8X2lBi6KMr7nTUX1IbxPmeqxzh34bg20hGkfUhirI8TnwgSGavB0pFrDhjn50Cts7WkCFZNuZ5RebqmA526XzkYoKkPYVaAm7jJvmOmg8XNShv7DmSKXCPGGqgvhWAxUDDPX7AyL8v9fFJzxPuimBdC4Csj8MQSLPjq26y1IMMda30fa+meFNbRFDGUsRh3CWd9zdw4o44wqxJqVrpAjO0YRhbCYJUIq81NJqw276DCn+dUfy0lbK1PJZd67mOv1qnX16fTq+rh9kFmkT086Vyhz73ecfftBfrc8zBcxfkD4rH2lAB5yVIw6BQydC5TIpYwcIPGYeEG8QIT68q1udxvbc5lLtsOsA/gdP9eMK5uwPjboTvIXr790LlAF3voY+esc3TcQWfdG7C8FWfvt8LWjrPvKBFvZ0fa30J7PXSfH2PnWhtdEW5Bo/ckTaVI0BknFF46aZIxev0SnX5AYbPe2N9R9w6X23Lvdmh0T29+6iHGSoMBPQF8eInQCvSeT/H9Wgurv6HGfq1SPai1d/W1q6//o756z7y+6vVmpdau1Xb19QTqazRToDkT10hHLN/8qeEHwOS9MJdF4/lxgBTwXVVn4R9i/iz2zzjJ9qhM1xE6T8YOr08Ir/vPEq8poyPgHLaFbPFEHORHMMH8iPB+QFZvkqWjM69xZ6McXMrM1xg3fCMP4sCn1SVsefUMlqyQvil+URYpaWLc3q838Ab+gsW1W5RSNXxEtfTA+6A37K1Uf2Bb6ZH86/hmNH6nyDG73ynKK+Xp/bm6NcwsmoC2K5tVZqxAG6qZsuuJ+P2OyB/MDTNzx+MDKWyMr5gYuhdJjE/niOgY98JmyQaPYXa2xBrpPx7XHwmwnlrkK0cljIIwkCAm0OmHl+j0b/QLSdUfbguuBwlowtEbon/Cg8xPXgGX1796fbcCPvMV8FPxXxF19lCHs2dUrU+ap/6rxWW3dv/c8nkrtOQcEtQZuleQMmZHyI4AHZ9fbFL/C4T8K5gGqD3TedcL1PDia/lGW0GzoxhXD1p5W2oGLq9KaqsJc5lfvvcTcaFYqdzjS7u+xL/VWqPpuvkppX+6aeE5U5faEZDEsf1B1SsHUubk3/aDD8e2eBYqRnWxLCJwveKV0mDxXu/hi38BUEsDBBQAAAAIAAAAj12Hr1oQKAEAABoEAAAcAAAAd29yZC9fcmVscy9kb2N1bWVudC54bWwucmVsc73TwU7DMAwG4PueIsqdZhswoWndOADSDlxQOU+mddMwJ46SAO3bc2CDToINiYqjLevPJ8tZrFpL4hVDNOxyOcnGUqAruTJO5/KxuDu7kiImcBUQO8xlh1GulqPFAxIkwy42xkfRWnIxl01Kfq5ULBu0EDP26FpLNQcLKWYctPJQbkGjmo7HMxX6GXI5EuIgVqyrXIZ1NZGi6Dz+Jp7r2pR4w+WLRZe+eUUZCxqlKCBoTLm0WBlQW/BQGdhQsyHWPMm801L9CJoOCWo6j4GM2/ZQYCjxPOEzxOudjeAtK9nuh+65wlzetgmDAzpiPf8fqzVlg0T4V+7FkNyYOsL4Zf2os9YeE1wOKajZpQKeqHdxn60Tjtmgm8CUjNP9Xew6e8VCHfzo5egdUEsDBBQAAAAIAAAAj10XnwpNawEAADIDAAAPAAAAd29yZC9zdHlsZXMueG1sbVLRauMwEHzPV4h9v8gN5SjCSikt4e7lKEf7AVtZscXJkqpVquS+viiJHbsNftHMLDuzu67v971lHzqS8U7CzbICpp3yjXGthNeXzY87YJTQNWi90xIOmuB+vaizoHSwmti+t45EltClFATnpDrdIy190G7f262PPSZa+tjy7GMToleayLi2t3xVVT95j8bBesFYnUXj1ZPe4s4mKsyRi8/xzJ2ogRzQCW+8S8SyQFLGSHhEa96iAZZF9+Bozii6QD5rQ/9ZFh9oJaxW36RHuibWfJLmDGZ56yzCtRHClxEooDKuLTNsk44SqpLVmrL11e0I/u6sloC75OcZwjTD3LAwXzY73I9lkQ5BSwgYsY0YuuLTnCol3BR0LPzdSPhTbmlhHMthr4eVnDU+iu+b4+X5EODY5aq16jCiSjrOzH4dgo7WuH/X/S4yn/4pk/0qb30cym+r8k02lsVu0Jx3euxyueYk9Pik9eITUEsDBBQAAAAIAAAAj11mF+wZ5AAAAO0BAAASAAAAd29yZC9mb250VGFibGUueG1sndCxasQwDAbgPU9htDdObyglxLnhoGOHcqWzLvElAlsOlhvn3r6k12wZjm7i/4U+UHNcvFOzjUKBDTyXFSjLXeiJBwOf57enV1CSkHt0ga2BmxU4tkWT62vgJGrxjqXOBsaUplpr6UbrUcowWV68u4boMUkZ4qBziP0UQ2dFiAfv9KGqXrRHYmgLpf5OqlwzemvghI4ukaBtct2NGMWu3YzOQFWBXuMrenK3LZVMIvdiotSNWz5jJLw4u1b6jux5Z/JW1LvN6iN45Mfd+Lv+b/eLeFjfLbviYU/E7xQeBbdJ2uIHUEsDBBQAAAAIAAAAj139VRIZygAAACMBAAARAAAAd29yZC9zZXR0aW5ncy54bWxlj8FqwzAQRO/+CrH3Wk6hpQjbueXWU9sPUGXZWdDuGq0aOX9fnFBa6G1mYHgz/XGjZC4xKwoPcGg7MJGDTMjLAB/vp4cXMFo8Tz4JxwGuUeE4Nn11GktBXtRslFhdHeBcyuqs1XCO5LWVNfJGaZZMvmgrebFV8rRmCVEVeaFkH7vu2ZJHhrExpq8uCK2+7OaPfbujTHXsKQ5wT/ETE5brq0wRTHVfGf9NIAxZVObSBiEr84wh3kbshYtPAxyewN7Q9pe96593Y/MNUEsDBBQAAAAIAAAAj107+5QRyC4AAC8xAAAfAAAAd29yZC9tZWRpYS9rYXBhZGlhX2xoX2xvZ28xLnBuZ716ZVhU37/vUFLS3aESQyotDQNIDkMjDQLSnUNLDCUq0g0CQ3enICEp0tLdDUMMcf/4O/ec8z8v73PvXfNur72/e8161l6fWJ9IdTUFPBxqHAAAgKf4BqQBAKBAAQCU91hPAABAvZ+BBAAAeGKurAACPDz+stsK4wEARoAiSFrLO/1gAepOtuXDfbyVMUtMLGxob0HMGRoTiYcFayNlfVlFMouF1W4qKtj+TUQR7Pvn3POPW7NORUlJ/vT5l8zz0vh09xdG4qqpP1hm8AU9eZtzZgiJWV3tS7mYFBgdmJx5KZ9SBn9r2xIPBGAXBJ2PZM7y1Wxd38VT72X42NVmiZ8NCy1hEhL99wZRfDOBR5ggc/BF1PqN2Tc1Ml3hEPbM1VC0VjxWSd5PB1f6E3dEYbFmYEsbhEesro7VPJJMjSS7AeB9KReo50waRade2+1GP3oheJlUrpn723RGU7+p4B5B4J15FkE4j5H9u4+JNGSLbEQSzyotCyUbpeENKXa4eEKYSLRTxxS78IMfy/qHU2Kxu4P58no6FPp4NuKnUKXXRUaNq16g8yOAVpizH5jRZCjG6j67wunsDVYfKxA7XPyFjurw8ORhS4EfWkhcRMAr6cKkJAEo1AAREcCdS8i7z/55c9guVQfexQdwZJ9VxLjDaOSIqDa4UfJUyw3i3Wd3sbV1LPcsUAtQY2Rgv5u1ZFvrr14wGoYqBzoyP6TDaRirB1QyTo/G0MUB71UXzzLLi5qaXqeekVx3VxaCUlqcr52Ax6Y/HOY/pbzeyHp2GNwf2i38lXKa21iE9chnAcAd3UwBCBIedJvdRMDnGFOxjGc1zdfF70xgyr/QgnxNQBYWLLuCMJYQM3CkukGHH1H2CriqVl8PKd/TDRGS5id6ClVCxzyNgK0clTy7wYRcSvET0dYUzqTpL3nPvhtu/SiMt5Ku3BZuCEYqQxqk3dmrWjSYXy+9ezfFWC5NAPjYnUMbJR4u3pNl7jPBFbOGgNMwUhN0Z66Cj1fgBo3Pe2L59mjWoFvS6OHiPYaysrIYpGe5hxa0I++GW4V2WWDcYWbgKk9n915aABnk8iV35B0FcT5td6a5Kk4yuQcBSS72TrxGtBm4qoA5Pu/QjJk0mdiDAJTUVVmoR1Lh/GqXnkVGKyLvMHhbgxJBapcZnQe55CXafZ4HVuIJF+/5o9VmzhPkN+EfoyC2QPK/Hxy0EooB/mLwYFg7Lm79nCW/gD6Wz7vPfq/VzuCBuzYzO9dy5z2hSmiE0535JZtr9wm3amMwdg99d6Z5hSvnGSl6VUbC2hsz/wlxwtgIM3DV9HTDNaWYfUxzXPT2zmh9B6UHCWjNbEaTGfbsASCVd7jmx3xK8Hde/zXVocH2g4M4YnQeDFsay4W6WnT3VhP+hKro3ZnE3dpHXig/NlW1IdcMGRkZFpBLaX4ixwk8QtUJg4ibuJFG20VFQEnuoVzOg8TM+M01HMmYyhYu/mLAAPPy1vnPkI8QViVjM/dz0S8uEgGrnY7Gk5rmzpQRX+TPJiezYMdyJXerTV50M7N+zLlnJNfMECGp9b5J3EQTyEq/FYYjcEHf8k2PgUCywx73gkhkyHcOqNI3/5Y/i2JM13NM3vXPWbX23eUkh7ILv60mi7+YOv4ePJaHeSn2eq3YpzBbDx97R037ZLLrhIRg3VPywYqtjxWIgr+mrp/cAt95ARB6EviObtCjQftJoGHu71Ve/ATMhE9TI0Q86WvECeTdmTA2DEoECMTeWcnKrIQSLk4EweHdj4RpBJmBQV9Rn0KZc0lNZ0iI8gH/V25lJPFAyxe8vEmY7mQvDX8WjeIvpLWY34mNKQyQi/MOG75rM4DmHcbDbtNanCehgCM1GHfYqi1WAc75Nxl8mSplWhuq/vpWWo+s/OcQIXWcGprDTMOXfqcNjDfKQa1OqC9aSL1LXWtXcf390+LCFhnJHA67yOaYmjlDZePWmw1KZIS5MUpzcnJWh+OTHqJkAqk6VSm91mUwGauZ1l5nLbXVXMcS11IWuRJAU1qceyo6xzzUDQ/y7j8V314sl1bx5OQ9Y/D2IqUM92+enOIJBAADOTqh/l8ZdD+PQhWW7vtycuhY0Zy4WQYE9625jETybYeQr9EZeBB6qK2fqMoaOyqczr4z+uYtv9zXLK56yXcZO0QBuPU8wRzXpZ2E3kD/uPUwcAQMnKIcpO/pDpUPQOdCsHwB6stTVQNVR9OchitbxcEwGV4n4/HaJsxXXFjPt1GkFrcizz6IROu2Siav9SjrG82OOjZCXTciSQh8PyLBqG1iuwEwNh90Ssjk0sAw0K8sPdxp8MU+OG44+h4jaBYiJAuylBrj4A7wzy6pe7arE/LpqrKiqKnpT4bnbIf0xQocypRbnad+q19eeFGR5/hNz3ECj9S6TDSvdw5r2x+QzfbBiYc5iiR4GbHDt2Xkeb6cmQhPY5fP7W53XNkflT4etH5IkQaDmPQFDwbsLmnFa62tJ2KvEmb8SotMBJYmZYSCoh5foeVt8PxhMdi+bzTX8UfcD7U297rjPtNfJJAdw02bzdE8x66K0PC7txSdqfAWxlx3omVNvj0anuhmAkliKoQbeYfHsyCOvMMPMA3r03fvdOQWQhkin0IblidBC2hE+V8jwiANywrM3fQf+cR3yWFsGaB3VhPiV5+HKiPa6T0wQV/VilP7MYhIqBC7TaIo3pBLadBOHjMa5PLxIYnpmg2PMMfoZgJmJbpRj1ZQu2JafyUmwGU9UOGxuho0UHcuGJ52/KzKLGvP1p8YUHEYCdfSWr61mVC9SpipxAQotIFRhUk9GEBfUUMCqbYd780mHK4StiuPjmxGI1kJAML0HjwgrV5SOl0duusF+BybfG43PeCJZ50fWHxLEIDMOwyDDfwW2ngX4GFtvaU3EUv6rKrEOLPiMLx353XiNc3F+rQc/4mJOYiUCyMAZ0ySaqhenN6DR5otrVJyL9VuagioQu9I1POlk6BcGGPZA4v/2ELThbSGCY6z0ogjHbjcl89oiG1qi9Unvr+50bHv43BDbirLFLqmkLvfRQ+welzJwCN/tM42FHpPO+l5zPBqA3xMbxWc/vkwjnpZd32sCPqfHg1PHl7IyNm9fw8X5hdbUya8tQ2KuFPsdTmcXZhsFeq06JXRx/eifdwDpxduXMiun2VflTijtLtaXnzWfuqbe7W9v087eFF7n4ojgcsYdOLuc6vV21RH+4GebbxSUhazhiuQYOzBYB5S6ZLdclGjGCgsq1X+pKbMBJKQu9lR0n/ptsBFQP9YHt6+WpDefc/fwyU3iSvhbVVDyhzFTnT3HnJRLDRU6pROrCXpojVlZtLwbgNValF33WxRs+GqvyyYHwQKLiky8RAJKmAm4POpbr5EHwMbJnjM2BlLEvUHi4kR97vA2Jyphisw1PXPg0EDN27GU2YEYxEhwjGodnt70+QPgyBQ8Hi2zNsqV4RHrGXLgs1s+F36zYYQSiN3dvewMHeE7hN3Tmac/sfPO5wZbjYVNRADDZTqi8qoxoP24SISVVAl6InIRl1OsFCHqjoPic3hKt0BGWiYBE/8fkGtuIz0p8B7kcQK/DPOOvO+F797U6XiqEgsqRAe0Q3+6FElaBL7X3eruoxQGOJhfqk1Vwi7nPdYV5VqBctP/HMocS2pEGbDmScDV+RxbDY/3CSoBoIH3fvr97vac3JyZILV6auxKm+G0o2Zo5IZj3P+1GAGPLRiDH5InSeisaRAYCoUVKA6y72JqHBvu/VnokuDsbw/zC2gQeHE2bvymfYRLrVQyN/vkjjX56MdYIrKDEXm5r3vJAiwyC7tCvDsXohHKcW+5m8Ybgro2f80Kg2iYFU3ojkVIZ+YrGhkWnf7qqUf5r9xfLwA4OZLPBC8b32G33Uv9yw3Gl7mdMPL6NH7am+LVsqHK15Dx4yA6Oyt8MfXWcEuXPbYvo48RKrJgM3RJqwA3M60RGrwBZGp0ey7d7O3khpesmvuGDpUg8a7RzYB9J90LBYw7XZ1h4WmCCFV1DR86mf2LdOY1XxvmW7olD8D3Gz3GsKqkPrPB1j2PX60MXQ+t5jNA2T73gRyGV4MnPbg5gqXiG4LojQOaOSFXBRefvEYznJjz8tJr8aGMtS8m4A4oQG0oN00TMI2nARbYfjMzehIe2GKxTzAp0HuvSDTrCo/Lmoavim3Xoh+qL+R/1oL0/vaCbbzsPtMBC3gHOEoyR1lHVNopFeTbRNZFQ7zKy6xK9XobP7ef3hvj4xTe8jaE8MQTC4m4xudV31urB/atqUthh5msyeFOSLquKPV4xe9JZzuBtYCLpJecrMVpEShx6H+qnnwRgCXCsQktiyJEBJWfesLMWI+hwxaMZbtuMtc4z45WQDGXjeSzwQBxslaXGKeh5KX1nMmWsuF9RbL7ampaSVlWx/TfkT4H3wp8AFImJZ8SVwQTVsSvgTf3AjGsbnnnZy77ZEL+v/SkwXJn21VZOJglqjKRWV8WDCo2Xqowmp3ELtrmbfRPOSd+qG22m186o3eW7IXPdzuQtcXEN23QQKTScr6+iBMWlBi58L9alDtWNUNLfVWXySSAIpVikueMRCzPU5xQ3FnND4HoK2kVckhSBoc981tPBU7Uy+zXdQPzAn8vGd7EGxeeOLtNZI2/Q5qTMgXiY/kqzEjN7BFn6m1Bu+N4T7M4WHoZU2h6U7S9/NT28Heh2yOmohrojekRWl5rvumIXkQFTy+k4Eu2sZ1i3alkQmgiLasWd61kWaXffDei3WyK9hve3uNe2lAfYu1As+1iGeQ00q6/muSFZvqCHsSOgTq2YBXH07fUsChhuSnPdsllO2gk0aCiUkBHSo72Hvm0kE8XJyP2y+Ofl2+M8Bkugo+qNQLGF7dqFFp+/HGvDvgMGRDCI23DJz3izUi3DPmsqA0agCj74bbDFi8EPdYgfZsN80WJXmqkOjNI+Q0ji76ccZ/OZnw6dQjoYnEg15RdqVs29O47Nu9d9bBhxyfFpq8r24bzE2i7xIpYV4rxfwkRC9alXUWGn73GnPK3woDE1lBa5fVH4ewbmhF7Q9MzYKy48wL1LSPNSdKEBmFwK3xpom0NllrmzcOM4adYP06aydJk1xXehlVLOTEVIg63IYF/M56g6/m4q9fs9xzld/MXEme48ezltgZNXyAcec6/hzACGod1Xp+sxCcJMpyz3KLfoQ6Iv6B1SLS8ETws9mRHSLaJTF2y/dIT9NCRvirLCnlcIlPPLH2XPTnlLEoVkB69cQbGcmtSFzkzU1dAqD0zAgTPFqd0thmdNBCdvpsXJ+Uw9pk2ju/KBzGrXLOZNFz4ucxWZMY0t4+3MfYPOudSWNLsaDjVBppuNp1H+p1hQ9IMrCd6Et/C3Deb/AmS6Cabo7GJ8qwVrs7TQMYWgOJ7eeXmmxmfLn3FgAAmFWpCeizsuEMkgro0ufzfdWc9NAXC6cgNXRxlagncs0iTBmetRGNYu1tTxJkUcCsuBjVEImD1FfWVYMsq1nMlt+XC+69pgQEGY4mTud4L2p9a7zYzY8VCBhRAAEqR4LR9mR/yerqMNQdvsADUFJuC2MYereVKjd6jqyS4QWMUCSAwvy12515gtgLmC+quhaaNswDTrp+ks6DJMpYoz4098xJoPZMJlJj0B/t79Oe+WswyIp8TCq11CAmQwSEO+PwduAh1Ua+9aHEJNvezocQj9lIyExcEE1tDQxT2z057m2UvMK/4a2cqpU1/kpMghC4KOGOMA/Ll2fiwb+oTfbMF1laLhmlJ3pfU/Tm+N4HN3GOnpuIiJqaGjhx0/W8sqPDerY+V21+7LPu8s+TwGM6q2kuCVc7yBZXzo9Qf/kzOxStt7Z+QwVNvFUmAutGfc0jEpBdOtqUdpxOst5qJ5S9VvPRg71DRmlZkcjHvdOw1e97TblqoHSetjYYxXtO4xm2sewHNmAAIuVCFHfL7058mAfQn6KGVyp+dgjef8G8v2XYYS4YZBBjuUTjW+ZvQri1tNRkQ8k8SjlIPmQ04W5BuMWq9GEWzwv8pLJXbyppzyaQPZuc9FdfrADfx8GVBJQMSa1ILGhfzzP1ZPrQq2Q5N0V6P9q4tFRCVb2N42NqQEEPOkbPcL1oli+CzMl/IRbESGRG8JIgMoYMx9Z/xlVRV5tu8emyqnIskF6iRoaVKLavz17UQ33evuXs6aHtIfovC84W66nfCfXsK0Qwf8JhfT9knXqysTHhthvSsy4lxEfsUWkSZvz6XdSxjfaIPCmCxoxKec001IUclQN6CI3ykknqoTXi5bneL+yTFmEtIYfP3lcRQCGXSftyPcNNbcIMDd7L6vhj3u7/QJU+W5YbO+lQ3wVxpYoSatdi6+nCMXaMA05ekqGnPib6VES7HQ01NbBrOwJuP9OtQYdnVb9wfQNtQKBeRebLB00KXJSo4PInvi3tvh+yT5QrYO7RxKyhK7D5QtIwotmJwC1Ivt4s2hns3olgu97dpVnCk87Ll8/hOb+sTStQTJ25LCx7JAY558Sf9B63Ts7X3/2t7lxXrNWcbp1OYLmrPmQE+tZzIliXbpkuGX2AGeOJqGt1tfRu4+zmKT23b64/6rgcTCeyHAIhKOPET4sbKwo2N3crfZmVXlWN1g+2UGG71y9ce3oJHJGZtlTt1/Mdofdo2He317fvdAdNpESBsrb35uwNaocwic7Gb7yaxgvmiZT4QNg6Ld9s6IMIZoq/WV6OWK3lWkrMRLjSurRhyuy8AFThQQNr9PZrLP2IGHhc2aw3CDPAjwClKjVB39UeQ35KA0hOVE2kJJjt5dunoeFT1+tgMhm1LPTn+RowEv+IOl3NTAMZZ5sCqrj5TLnfiPUonoppiyT6AL8aj9Q81H2UDdITAl2rq94VX+fwa33TC/dfkG7A7tROpCYrxRRMrifkDBfeLIkGVrwto8knSShLxVBVBnDWT2BVFlU41Tjgfme+aop2noze2JSregqVrNG9Hf5yMnpSFdlUeNLW8wwo0HdSJRaipCi5Nbl4LI+l9qf4PH7FXTN9JszfyMgiAfWSchBxbj0XSKokSyFqVu9BGMKgZ4v+D/J07UaySYNAZbLCf3GL+6sjd26DF9IFLmbHaeC9Wf5Cx5wC8ZdJ2FvMmXcM4IfEGbTGFKrZZ02RJAzMYwxKovcI9Fazhod7UlZUoy3PCEmfuk0T18+EtWVtyGjjxoWNDXoDFTjo0T4JkblokjB3ThOqSYmOUmmnF3uTdxokUgcHoPbqy5tFa8+MZnX4AmlLBcnYPfE9nYbDJ36/uLhwkGBjNoi1HNwl9yvljgmAfTHLQNuTqAn58KEGZ2r0LeN/EJAqe8eFrgKC8N+fwFU4yNtvY8hs3jabXQsdlcp9XZrVn3qcjwOWOehyaECrbLMp1ov7iD9n5B5kKDlY+cP+OlQvrC1uFljsw/prGLf0VR4ZGCBsWfQ5+Y6YMOHL1ez3YfYD+5azCy9VJzTnTo28XxFjM8nYRS9qZkLvbq9LrHFMDeg0LBXKG5okvyWyfKtwOnsJcxRMXFBv2a6/UadmjqriS3MzWBKiGvKoO8LKy4qcUw/y6DFYLv6DltJLmHryQtBMUpD9gREw15AdV7hupl63tBppVbp3TvJiEfvomA6gstdeEuf1VmZl7bBr2kjljTkJYlMfGBLyjHpgE0Nn5HiGBVDfcPM8ALwXKbNlgTUe+1NuYacFl443UVxdd1qPTF5SpwoLaUdRkY7WWatbIvUH2fJHxeK9GdUj6GyP91bbbXEam/0xSGL7+aj15IJFYy1bblr+lO6ph8nJ9dzEOANZrEuhe+HM5GaSBRLlrs9S3aAQiXBXWh6JBm+QWdrXaSRA5SVZURyZlezzj/6WRjwssiJVWFDI6A2DBXrC9VHo7xhwk77FMCDGzn7vWefbcXxxkOKLyg51vaBrpddad7NcFQBz3woFUq/RUqdWztJMFuBpZYVBtSsK4xEfWWSA1/IG/jiNQ87edj+H6YL4lrhHdNw8tZIk6KWrFd8hi3KsjDHtrs3LAxxd4uIpIQQrWGe6eVF3mZkAOrzHOiQgEa6i9P1inCLClQ3jVaoJbvZvjbUfDnDE09EL+jAPT/Wni2WRYvtMthkh3mImRpZGYeXPb6CpJgDTPyfGwXXWm/QkCVx1ERlJPN5VyQ5e7Y/0A+OqquhN1ekuxmAFVlE+diT//tYETwd2p0cB8/feu4y08O4d+HscZDTFX7Ax45clxbQWXGnv0cmnk62oO8LNz2GE+aQkRuH0tSKNs5nxoH19OEm/3puk0SfF3d+Wnit+Jf0YrZBdqQqC7agf6O82xUmb/qEa7VtQzWZ+ivTAp9WjQBf1SzEcI1cSRfl5UduBnt2n5zlams/hoPkb9kVmqMa593S3x7Z+4dpV3MA4YtVH8/PqVEmS4FToxO9GZlzkf/GH9oxhR0q8ksJsrGMHi59/9WMOvyxpzqN3T44zPvgB1d9xqbxeqHuXnc2WYcDlFYZQNZlTXkv15Uvcnmn7JKw3OctrPbj4G+rXRKNVR33An1fp3SnnwoC5HutQ2frPof6ysrJhb4V4AIjLS845ciVZlL2jhT+4yy+UYwElo0NyLEAa1DP1g79YlZ8ShNd+s08U7PiSDHtR0um769y3r0Eg4n/Up2lG+DmXaQaFvCRTlXGGVrPxfbv6a6aoznk5VSFUvXdADTEP3rkTT2G6sM4+ozeLHqU0ZZjMXyovBZDPD2ucR+Jd0i8A9iZqtAM5rqsWqpQXNc+0QuVLijNRTW9cv8AQOdw+M4/22asggd7qdr4aQ2ILL90zY5R6mkFHUT7WFLYd9GK7WAEFoML8pnoz9s/7EdVuQp9evfrs8oAevBx+d+wXBMiBlRUBgEo0KvZq3elCaNGdTZtwZYAUzNx6JHejAaBhDST2z30846C8C/1ZQzCLynb3ij2foffkpdZK5NvCV71d75k6UDqT8+X33b5EmvedCDy3MZEQxi8wv3EDqGjKiU8qBHm8GF76kln6aP/g6FGcBtrwzk3RKckyzT287WOSehtryfDorkl+DYcp5VS9RBMYrYeKJ2Ug2tRvsPUFW8xIcwuSOtGTNQ06hmvNNKuUqBGvVxcJTL9UcX5eQlgX+bNhlvt+bvOW1ipt/uBIElTCKQDUC7TSPAqtXkp4ExnhqiQaY9FRp6mw1nS6ANL+R+6WaCCj2UBVKxZZ+s/tHhfdrCUdoR6Fo0F0b68KG56R1M+u9vL2kwVC/re2pDcygeAWm5/LjTsHCwGGpFOFF7h25Pxc2PlMuYSTkwI67KYLcAuvwPo7hRx+rVd7YnXl3iXJPpvc8OdK5IhM3ZNPHhuimD9T3aAvi82XsqZW0qFK9E5RUArScRW5wunkKocnxLL3h2pKlyI8+jPIZMsvXnzmC5s8icDeV0sYpn/kIcsWJJ65sGsfM40608eOm5oDHuBjB9nl5MS8IZ0OeAuoODPNbZOKuYxWD7SZbauZbQz2Eru4cKCHbMtbzM43h6kyPH0c79C/4ZaAwzKdNfMmmdPShlqaqwLbcHrhczMeHzHUNe3iLH1Ol80bH7z0QVb1kHXWDUn8sB2gdvrpTbqsXyugOD8lQTPVjDbYYyVLM4XI//VXY+bfSwJteJ0oyrEyDNwb47655t6ZPnAdgaNSgvwU2HrzW2j2jA1ni9tiK8ucGz6DDAGSr0bpvxTvp7dR/eGo+8hxY20o4zilDB8oOFUy8EKFaN4RqDH7ec/hkKAov/+q0aDotPhiUT1VRGHb7MhaJzJrliNy+Woma6pvIBiUL/gPNBnB8yyvRbyCnL4Lt/SPH0fYyxJAg302WizC1pwkKZT4iAY96o4A7p16CCkjIwttyjtCjN5m+4rsZRjLTdjP6Nl4B7rQZcxEapREkxrv69JKX1QZfGQTbuLS087akWiZLFrqP2Z+a/wvtbRKLb5qQg4COL86wlB5K9qLyINsMiiCay+96lIyzV5ExmGzUIEzMGVsNmOcK/b9n65cpdZ9YVy90puNq3Fl6z0tNHla3UaSuyES6qYj16tPwOgExPHRjCd8tNH+Uoc73Y91EeNgsfNH1QuzMa5C9RoudeI/QJHSAuZmCnyTV08RKiNO4W/xEuxg+u/sI4iwu91zpX4OZcbTSKNUQSHiYI43UqvM6alaZmm5RxtR7q9JLv0mwKfLlChQh+ixa8RO7CmoeqkNxmqRU+ZN83YGmSq3alGvROxTbm2CGyorQiqbOg1OtqttjbAdHYjREUNZ/povL3ObHkGMuLiw40DR24rFz8ws07hHeNYdkS/3FTD3DMxOCxhTaSiD7mES70qFMyvKfQW/GpsXPJIOwFRKmNAEd3OZREyADDaSZHFFFGDoWARhcNMkUR0C73EA+co9Lhlyfw0VmQSQBO2pyIXEIkWF8CLGIbfwuOEkEN8Uzy9sbGvKvr4ymEEBj55hjO+hBWGy5yYEf0M9RlhCpzG0wAKO4LQWfuB/VLzY1j1znd0BU78TNEkbx/XqSzpKhpszQbkbvvWt+D1nBcw9Zbo8DqXYRS+YPzwiFgMLfXP1DdwDvAmieaQeydPXzX/VrvQlsfeM7gbuJWqyOVCDgaMnAaWOYEM4JWTwzobd9T+8TS4BHLHF2VkRch1w1cZacO0aRoeK0nG3sEQ4NQ5vh/Zb+nTFODTKl5NXTR4sOKlxvK6ar3C3/P5hHVC37e7Ot+MjAWvY/Pt2u7pG+D04/0kaDjW4n5j4I2BSaapyIZejBpXzCPUYNik8PDwyW38z4pmlpRp7Aza8HiMFBWOUvXJozR45Q5NAvyAqHjJmcxoVzi+gvlmhGqe8ryvqM111SCAVx2KFAAAIZx6zAKTJH56N66I0dukh/gEuxeW9cpblnHSp7sU+eyIek+MB142WSOqyYl+czrlEamwfPLxc5ZOaUfs/VivpFR2F1xgAEeVYVLvR1hpSWGdXwMgFhxVaY48eoi1n+s8lxqQs8cHRPP/Tz9Yxlrib3LbNL7+Gw7jN/rFbXyZebPj+McHJy0KHSDEITQ39daAnpUzNjhq90XHG0TAYaiADX7bWenCdNUmipP7RvXLX6DvpDl4SF/scizfN0c2w5XCXH2K1vDps8IscOf3m4t1jK4DTW1utk+OUBLlIpb+699PIrOcW1fzkPPZ/8ZBZHuZPlcl/XWjeNnTGX1uIA1s+DMOm3f192g9wm5+6KJsTU058DpTSWjH/rnqdLZWDnGiUC7TiyA5xVueDQ9vgSGVErvvIf4rehI8fGy/Rkt9xrm3d0mqwJT9AvVG44onVZ9J022kkgqtUpdNbDNerB18zVkqUGs/9+qVOpCQL2qqJ+Pg69XDWc+sfBsKaSI2iMz1R8YqL04dJLuIuRZ8pWkUuqhDfSlRlHG9w6TUYZQ5T9uXZsOZ4UsQE4djo5KRQO02IvHKsjMn2kY2QqpAKBvK+NqE8qaNiZpw80PLIQgeWeC1RE9B0zEeRMsiqfiVWscq0Zy+KeZtu8qbXgx7NFPqdMygn3fy/q16iT8R3swgKMl4uupwo5GNoAb+ElRlAiLRvaU0jGqlvCXpMLWDMOHK2HAy1qLSTkSHqLlQZnnwb0Xp+AzJZsppbNWFnNg94+8Dt9eerqIxNOJbUv5m1sdGB+TB/tj6iaWh2siY5GWK1yCeWXLuvedazGP4na0pWhCOia430nIlSaFxdO2CEh4lP50QYMO46qrH+ycGlW5jZi4bDmGE/cxEyITI4b3o5xUk6FWuog9EU/mSsidTcgF7audq11NzizcHXsPb2YUyUKsf10+92SeWtA0ci/hGPOqkQFV43ATcVr/xeS2ZCHWnR3tOyD7+cmldPZUJVoTGNXk3hS3MYfwH3Z1PAybROu/bGXzI7au4bSvuATHP4IvExa3iajlU8rU6zKCWgQSss6wwbjggXknH+rfWVYinLbclsaa7lTjhIWvZn5qNXfpvJo4p4Z4CZU92tforgV6m7NSLUdwdfsWIobKzPbBJC2Wna2ubiZDf0ZSObE1ahO5G5vfsX52TbPwJ01jkqjcsKkoWvdkGBOjlx1jU08t37ERoqT0t0gO0BvvEOqVjaRxwkd/pENlxW4fE72MjHAx3yz5e3rXqWwPmuPIBVrGaq5ndWiLN9Ayf7ZtPqa7bbErbEmLO8vuxTWDGtMBKzfJ0g/2C4pwlX1z7iPSVud+w/x9OO9sPt5ScDMZrXZ9ZSqIUa+ccCRP5HwvkR2hkROcK0rtGWcj+QrFgSr0fiYqO2C9tCkGeXzmK6H/EtG85Vz8WoNDXL74ulpvVtSYMAbnInqOkTh0pWm2q39O+BoKwEt/BTMZf2p8tCsu+jNbK7yhopVjPcrHdUz4uPXYkqZj2xFUm0ioBxAyJUqRAxvOXMSPpOwZg82/ZXW0tQdFLWXMdgYhWxxWDWIGrJrfpKr3XYzhY7dVTD3+t0ASPxnVX+Iw5mPDfNO1vsxMwzDB4EX01v01k/WCPT57oWz25UJcFjzp0drKeqwLPbO0VUyPhSPPs+h0LJDWBdFQ+yYxOgO8Gl7orXOn9CHpQlt4BplOpbvuPmiINsbx9+pt6NS04adoc2ix+gXvTG/I9qpJJj7asjT32cIR7touTF/W+/15YIyMBi9/Q9c8pT+av+rdIlBwhqINXnMkiD1M/C5SNI+vU1siqiTbQIo9cjuch9AlKuLCNHk57ygNIpZGahfN4yRew2Q/CoQIh2Kqcgiq1iV7Z7mfC07Fe/xj7rbo9DGqQpzmu+7z89400bDfvVGskTA3rxfAnWjAZ8BrxN7/u8CpFEhlzhIOPLkcLoCncTGu/lgfJ8JnHN2ECGD+INtbJXI/Lz8LyH3cIR3RmGmVk/VPr7YTBXGOj4YNwggwjDMgMzgUduASNDeQ6zxqG9oAO5VDTwXRJtmXr3JDsM9f7lLgv8VivGqh0nyG7jR+iacOBRy5TTSqb9XrbMfdaSL85EvGzLW5PYZmyg5GMIQvocF3IpDUAXvWl5m3qXSNGgqY0SiO0ssgCLbcq8V5xQVb+mll/BXT7F/nym9VCZfJPbFeDkNBjAJqE79BL+JorncHYS8XbCQf36dfKBtwHoXnhX4rdKkNPRgSM0J9mClAwBcE7hW2Mwm/2UjJrXuQg8Ws9SWMBM6Ai2H5zO3oY1x2kR0w5vtS1xIHjlIvwFW8y0lv2eGOLVTEwQ3do6HSHWIEIyRdmZe3dCzjP166ATyQhjuyXdfZcofCiActvxngn08ApmMRbq78I41/xil4VN/JEOPTkWhVx+BkaxYjYboKVgkbyZQZPihu4twbsu481ThcNa9V6+PUFCLqV34vcc74SIjjfafm/HK16bYO+aBoeJV45wwANQOw+XPypSHNfIWO0H7J0WgKR/Moif7KnfCu9KDMy7yK0s8tH8RGfurMREHNhCSfAPn+gO4g5ig92H2zPoZCFCMjsC/LVr37Z+igOe5B3mq2ygHOV8PyybZSSgfv+v4ZSX1GFmLmIsH2THZbjmMTcGOtUfKECEZGobGiw7GkeAWI0ghUox7WuV8hbx4/wBNAIooP/Adg5lTGA5Hpkdg3PMyNCvkf609U/rYHALamcOHMpOkokTYFFZuCHZJezNZkYAaLKf0yFoTi2xIFd0JgZe4rk3SJB5cIC29kYdfXo0twQBFQoLyl0bcud8H2anKkI9Qn510QMQng1tjJ/kAchuMTAVVJOJw1Wca9PIBqZk6QR2S2puxAhZhEMV4SSZ/Xdos/UVYT5f1B/TCNVcPFt81wSo3uz7bgkpRhgJaZg1XHN5jqHvxT5U1B+ydxo9yebaNf4iFz7hJtEsNEd8U26aEyEO2J+bfakl7LlKHnYPZR9J8s5dcgGvyMqKc0nGNpPlRlIPOIqktwAfXgKyMLMhlyTQKPzPVWlPvAS8ElfdX2BDl8/dy74f1j8UR4HRljnuKZiFsT8vjVjOHS7VFCaMvmbzef36tOlwaklXYdq5YERug0wvaS9ljP/TAdusbe4LXGTNE+jbjnJux6BlaL6EVzr7ulxYu2SSwzWxtzYIW2hmEhHzrBm9sxcOjUwxQt1K/H441XFcE2f/Uoke0blz0mZYfyFIdkt9hTo1x3zV9v1wZ/DWUUieVOHOyAHTdaHssmj7LVaUcT/Hinz2qe6r9A6X7JbrCAg/oeJMVs7jnH/cOJuWPbb85jSpAtZu3yRbvwm236NQuuMCawE/zNb3RXw2ye5cknZ+tRvAXFnFeLhqCB7Mwnvqnh5VjB25+2OrZfNmrlx3+o4D41Ch1kRmhUSM45Mk3d8IFMeG+f8MNzkCjVq8N9Jbd7NkL8YBryCXJCwoxsfoga+SHRbIPXikYrruSx8NZkPMQPRl6a/TPB8KO1l0WzsO/mbn+DbCzbI465RTN3MYAxl/gdHYGh7aHQi3nP4GHGlEdPe77kt9LlTrMiOWtDCzgs2tJu5IV7iC/cQrrpgLNcIjzLJUprmNfLQDhpACMD/yX6lwJHsXL4jeY/k2634/UTfXcVPGnAZhPZzV4fv7vWVALDwAJyQBAMw7tDEMCfF9j7ZOc/1TG7x/NM9P66G88dEsy91uoQk3zk8FPUvj+4K6lsLCGDpb0AHwKm5IsTQO6b4zE3HXZJs0L9LNHjNf0kkN4ACoRDYXZom2hatGdEIHhhuXZh8zXXADJZJw/+vkx2Al6WjboNu6MaQUlVd8N3Pk5ZNt3OKRcbJysaaWEh+nCTxVrdyue8PHc2x+QRt3KrEtQbKjPGZXzciKJ/LZv4tyR0VDPt6OkYwS4B28WVP5oGc6k1TU2zs0LzuCqe7sSKEgkVvMgHpcTuz5KWLVEsADX7MvG8nafrPbPhqJhzwT4OfXavXZPfWFL8J/+Xbqf/t1jTok5yIraQF4QrbtBvLy+VQadfuuWG0p5dGVg/sDibsluKaa66LxuQCvhF4XR4t/R0UpR3PGi/L5xcEm9RI9myDEGOKjLX6UUMUeb8KeZDZTjY1U/iQyXeEdt7bLSWSIAbb2/qjiIaaCoE05P2MIESr41EDX7zLZZZC5Rj8x1rUnW2F0wjcSHCcZLm70L3HOCajBwRgK6X+KVdAdbyvccUVMOBmC8zFyFxvuBgItutPtL/lvbO9tb7PtefkP2Niu9WwvLibeLb8aBFmWdZQcAILQIJdEuht3p8RERCh/A4Go/79jhv8vbyX2QCMFe1xwOKp7Bz5JwACwyC2MeqP3M35bssbo7RJ27DxVb30yjTQsL7lDQoRkT7orCx/eHXaReUm5P/ubdqt5CbmbkALPWUCEZE66Kgu93j+GptxdewFBs5BLGQnsjzoxWq0Nj2FBuEHO1XKyeFt3zoqNcmc2WLCndmygai7X8cNqmBn4aJnRTX9CXP2E9vsk5FLqX7X+z/7aDt3EmAXkUqpHE6yQexj8tzQvr1spbmca5FK6h6hf+Z/qhV672/1oNy0A/l2dfgayUoZtmzvpCX/1Vt79HcmfHg3+JPj0QaYmE22ffvIGjYqynnbQejwjlZxvDeW2OezSPhpTyXm9K7H9G+cLg79XzwlaRkaG4ozMZ9j/bGzfhS9ehe/uUpfgxC+kgXhxd4+PYMSyP0T5dQSuIx49C4UF3DaSD8+tdsm5HkplJDBN5SfaCK/dVUgD+X+N32zAaXJMnPMcgwJyHM3GneD9SSjHL1iUqhUJ50UsNuswF183bvVBhGQLTwYkWP7G24qXDz6Yv51oI8RYP/Bj6XBeGvmYA6dhKo8loYnvbU2jOtey4nbrAx7GNWO/jjVjIME/H4BDGXFSYVOgBbSM3so43IgaRxib2P+lFedv6J0pv4BKlMAT7q9Cio7MPQxmc44SynUMVrOY6fuxWIIjyrgd20yQCyjCtHabUP1l8xTZuL3dL9s6CqCMbibLlcK6f0Rz3QmHxy7Knx51gSbaR+ifopspcpnTQ5adXGepHsR35bcpGsmMOcs89sjp/DuidPOAtzIFPwg/C3HIzzNcXjhIkHvwgP69fb56AArV0t2/pa0GAAAARTk1ULmMacj/AlBLAQIUABQAAAAIAAAAj13pSyXsJQEAAH4DAAATAAAAAAAAAAAAAAAAAAAAAABbQ29udGVudF9UeXBlc10ueG1sUEsBAhQAFAAAAAgAAACPXUCgUwm3AAAALwEAAAsAAAAAAAAAAAAAAAAAVgEAAF9yZWxzLy5yZWxzUEsBAhQAFAAAAAgAAACPXY+qccVEBgAAHSwAABEAAAAAAAAAAAAAAAAANgIAAHdvcmQvZG9jdW1lbnQueG1sUEsBAhQAFAAAAAgAAACPXYevWhAoAQAAGgQAABwAAAAAAAAAAAAAAAAAqQgAAHdvcmQvX3JlbHMvZG9jdW1lbnQueG1sLnJlbHNQSwECFAAUAAAACAAAAI9dF58KTWsBAAAyAwAADwAAAAAAAAAAAAAAAAALCgAAd29yZC9zdHlsZXMueG1sUEsBAhQAFAAAAAgAAACPXWYX7BnkAAAA7QEAABIAAAAAAAAAAAAAAAAAowsAAHdvcmQvZm9udFRhYmxlLnhtbFBLAQIUABQAAAAIAAAAj139VRIZygAAACMBAAARAAAAAAAAAAAAAAAAALcMAAB3b3JkL3NldHRpbmdzLnhtbFBLAQIUABQAAAAIAAAAj107+5QRyC4AAC8xAAAfAAAAAAAAAAAAAAAAALANAAB3b3JkL21lZGlhL2thcGFkaWFfbGhfbG9nbzEucG5nUEsFBgAAAAAIAAgADAIAALU8AAAAAA==", "header": { "xml": `<?xml version='1.0' encoding='UTF-8' standalone='yes'?>
<w:hdr xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math" xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" xmlns:mo="http://schemas.microsoft.com/office/mac/office/2008/main" xmlns:mv="urn:schemas-microsoft-com:mac:vml" xmlns:o="urn:schemas-microsoft-com:office:office" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:v="urn:schemas-microsoft-com:vml" xmlns:w10="urn:schemas-microsoft-com:office:word" xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml" xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:wne="http://schemas.microsoft.com/office/word/2006/wordml" xmlns:wp14="http://schemas.microsoft.com/office/word/2010/wordprocessingDrawing" xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" xmlns:wpc="http://schemas.microsoft.com/office/word/2010/wordprocessingCanvas" xmlns:wpg="http://schemas.microsoft.com/office/word/2010/wordprocessingGroup" xmlns:wpi="http://schemas.microsoft.com/office/word/2010/wordprocessingInk" xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape" mc:Ignorable="w14 wp14"><w:tbl><w:tblPr><w:tblW w:type="dxa" w:w="9706"/><w:jc w:val="center"/><w:tblInd w:w="0" w:type="dxa"/><w:tblBorders><w:top w:val="nil"/><w:left w:val="nil"/><w:bottom w:val="nil"/><w:right w:val="nil"/><w:insideH w:val="nil"/><w:insideV w:val="nil"/></w:tblBorders><w:tblLayout w:type="fixed"/><w:tblCellMar><w:top w:w="0" w:type="dxa"/><w:left w:w="0" w:type="dxa"/><w:bottom w:w="0" w:type="dxa"/><w:right w:w="0" w:type="dxa"/></w:tblCellMar><w:tblLook w:firstColumn="1" w:firstRow="1" w:lastColumn="0" w:lastRow="0" w:noHBand="0" w:noVBand="1" w:val="04A0"/></w:tblPr><w:tblGrid><w:gridCol w:w="1269"/><w:gridCol w:w="4629"/><w:gridCol w:w="3807"/></w:tblGrid><w:tr><w:tc><w:tcPr><w:tcW w:type="dxa" w:w="1269"/><w:vAlign w:val="bottom"/></w:tcPr><w:p><w:pPr><w:keepNext w:val="0"/><w:widowControl w:val="0"/><w:snapToGrid w:val="0"/><w:spacing w:before="0" w:after="0" w:line="240" w:lineRule="auto"/><w:ind w:left="0" w:right="0" w:firstLine="0"/><w:contextualSpacing w:val="0"/><w:jc w:val="left"/><w:rPr><w:sz w:val="2"/><w:szCs w:val="2"/></w:rPr></w:pPr><w:r><w:drawing><wp:inline xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture"><wp:extent cx="577596" cy="548640"/><wp:docPr id="9101" name="Kapadia logo"/><wp:cNvGraphicFramePr><a:graphicFrameLocks noChangeAspect="1"/></wp:cNvGraphicFramePr><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:pic><pic:nvPicPr><pic:cNvPr id="0" name="kapadia-mark-1-scales-navy-600dpi.png"/><pic:cNvPicPr/></pic:nvPicPr><pic:blipFill><a:blip r:embed="rId1"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill><pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="577596" cy="548640"/></a:xfrm><a:prstGeom prst="rect"/></pic:spPr></pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing></w:r></w:p></w:tc><w:tc><w:tcPr><w:tcW w:type="dxa" w:w="4629"/><w:vAlign w:val="bottom"/></w:tcPr><w:p><w:pPr><w:keepNext w:val="0"/><w:widowControl w:val="0"/><w:snapToGrid w:val="0"/><w:spacing w:before="0" w:after="0" w:line="240" w:lineRule="auto"/><w:ind w:left="0" w:right="0" w:firstLine="0"/><w:contextualSpacing w:val="0"/><w:jc w:val="left"/><w:rPr><w:rFonts w:ascii="Calibri" w:hAnsi="Calibri" w:cs="Calibri" w:eastAsia="Calibri"/><w:sz w:val="17"/><w:szCs w:val="17"/></w:rPr></w:pPr><w:r><w:rPr><w:rFonts w:ascii="Calibri" w:hAnsi="Calibri" w:cs="Calibri" w:eastAsia="Calibri"/><w:b w:val="0"/><w:i w:val="0"/><w:color w:val="1F2A44"/><w:spacing w:val="40"/><w:sz w:val="17"/><w:szCs w:val="17"/></w:rPr><w:t>LAW OFFICES OF</w:t></w:r></w:p><w:p><w:pPr><w:keepNext w:val="0"/><w:widowControl w:val="0"/><w:snapToGrid w:val="0"/><w:spacing w:before="20" w:after="0" w:line="240" w:lineRule="auto"/><w:ind w:left="0" w:right="0" w:firstLine="0"/><w:contextualSpacing w:val="0"/><w:jc w:val="left"/><w:rPr><w:rFonts w:ascii="Times New Roman" w:hAnsi="Times New Roman" w:cs="Times New Roman" w:eastAsia="Times New Roman"/><w:sz w:val="38"/><w:szCs w:val="38"/></w:rPr></w:pPr><w:r><w:rPr><w:rFonts w:ascii="Times New Roman" w:hAnsi="Times New Roman" w:cs="Times New Roman" w:eastAsia="Times New Roman"/><w:b/><w:i w:val="0"/><w:color w:val="1F2A44"/><w:spacing w:val="10"/><w:sz w:val="38"/><w:szCs w:val="38"/></w:rPr><w:t>TEJAS S. KAPADIA PC</w:t></w:r></w:p></w:tc><w:tc><w:tcPr><w:tcW w:type="dxa" w:w="3808"/><w:vAlign w:val="bottom"/></w:tcPr><w:p><w:pPr><w:keepNext w:val="0"/><w:widowControl w:val="0"/><w:snapToGrid w:val="0"/><w:spacing w:before="0" w:after="0" w:line="240" w:lineRule="auto"/><w:ind w:left="0" w:right="0" w:firstLine="0"/><w:contextualSpacing w:val="0"/><w:jc w:val="right"/><w:rPr><w:rFonts w:ascii="Calibri" w:hAnsi="Calibri" w:cs="Calibri" w:eastAsia="Calibri"/><w:sz w:val="17"/><w:szCs w:val="17"/></w:rPr></w:pPr><w:r><w:rPr><w:rFonts w:ascii="Calibri" w:hAnsi="Calibri" w:cs="Calibri" w:eastAsia="Calibri"/><w:b w:val="0"/><w:i w:val="0"/><w:color w:val="404040"/><w:sz w:val="17"/><w:szCs w:val="17"/></w:rPr><w:t>29 Walter Hammond Place, Waldwick, NJ 07463</w:t></w:r></w:p><w:p><w:pPr><w:keepNext w:val="0"/><w:widowControl w:val="0"/><w:snapToGrid w:val="0"/><w:spacing w:before="20" w:after="0" w:line="240" w:lineRule="auto"/><w:ind w:left="0" w:right="0" w:firstLine="0"/><w:contextualSpacing w:val="0"/><w:jc w:val="right"/><w:rPr><w:rFonts w:ascii="Calibri" w:hAnsi="Calibri" w:cs="Calibri" w:eastAsia="Calibri"/><w:sz w:val="17"/><w:szCs w:val="17"/></w:rPr></w:pPr><w:r><w:rPr><w:rFonts w:ascii="Calibri" w:hAnsi="Calibri" w:cs="Calibri" w:eastAsia="Calibri"/><w:b/><w:i w:val="0"/><w:color w:val="1F2A44"/><w:sz w:val="17"/><w:szCs w:val="17"/></w:rPr><w:t xml:space="preserve">T  </w:t></w:r><w:r><w:rPr><w:rFonts w:ascii="Calibri" w:hAnsi="Calibri" w:cs="Calibri" w:eastAsia="Calibri"/><w:b w:val="0"/><w:i w:val="0"/><w:color w:val="404040"/><w:sz w:val="17"/><w:szCs w:val="17"/></w:rPr><w:t>(201) 632-1529</w:t></w:r></w:p><w:p><w:pPr><w:keepNext w:val="0"/><w:widowControl w:val="0"/><w:snapToGrid w:val="0"/><w:spacing w:before="20" w:after="0" w:line="240" w:lineRule="auto"/><w:ind w:left="0" w:right="0" w:firstLine="0"/><w:contextualSpacing w:val="0"/><w:jc w:val="right"/><w:rPr><w:rFonts w:ascii="Calibri" w:hAnsi="Calibri" w:cs="Calibri" w:eastAsia="Calibri"/><w:sz w:val="17"/><w:szCs w:val="17"/></w:rPr></w:pPr><w:r><w:rPr><w:rFonts w:ascii="Calibri" w:hAnsi="Calibri" w:cs="Calibri" w:eastAsia="Calibri"/><w:b/><w:i w:val="0"/><w:color w:val="1F2A44"/><w:sz w:val="17"/><w:szCs w:val="17"/></w:rPr><w:t xml:space="preserve">F  </w:t></w:r><w:r><w:rPr><w:rFonts w:ascii="Calibri" w:hAnsi="Calibri" w:cs="Calibri" w:eastAsia="Calibri"/><w:b w:val="0"/><w:i w:val="0"/><w:color w:val="404040"/><w:sz w:val="17"/><w:szCs w:val="17"/></w:rPr><w:t>(201) 447-2922</w:t></w:r></w:p><w:p><w:pPr><w:keepNext w:val="0"/><w:widowControl w:val="0"/><w:snapToGrid w:val="0"/><w:spacing w:before="20" w:after="0" w:line="240" w:lineRule="auto"/><w:ind w:left="0" w:right="0" w:firstLine="0"/><w:contextualSpacing w:val="0"/><w:jc w:val="right"/><w:rPr><w:rFonts w:ascii="Calibri" w:hAnsi="Calibri" w:cs="Calibri" w:eastAsia="Calibri"/><w:sz w:val="17"/><w:szCs w:val="17"/></w:rPr></w:pPr><w:hyperlink r:id="rId2"><w:r><w:rPr><w:rFonts w:ascii="Calibri" w:hAnsi="Calibri" w:cs="Calibri" w:eastAsia="Calibri"/><w:color w:val="404040"/><w:sz w:val="17"/><w:szCs w:val="17"/><w:u w:val="none"/></w:rPr><w:t xml:space="preserve">tejas@kapadialaw.com</w:t></w:r></w:hyperlink></w:p><w:p><w:pPr><w:keepNext w:val="0"/><w:widowControl w:val="0"/><w:snapToGrid w:val="0"/><w:spacing w:before="20" w:after="0" w:line="240" w:lineRule="auto"/><w:ind w:left="0" w:right="0" w:firstLine="0"/><w:contextualSpacing w:val="0"/><w:jc w:val="right"/><w:rPr><w:rFonts w:ascii="Calibri" w:hAnsi="Calibri" w:cs="Calibri" w:eastAsia="Calibri"/><w:sz w:val="17"/><w:szCs w:val="17"/></w:rPr></w:pPr><w:hyperlink r:id="rId3"><w:r><w:rPr><w:rFonts w:ascii="Calibri" w:hAnsi="Calibri" w:cs="Calibri" w:eastAsia="Calibri"/><w:color w:val="404040"/><w:sz w:val="17"/><w:szCs w:val="17"/><w:u w:val="none"/></w:rPr><w:t xml:space="preserve">michelle@kapadialaw.com</w:t></w:r></w:hyperlink></w:p></w:tc></w:tr></w:tbl><w:p><w:pPr><w:keepNext w:val="0"/><w:widowControl w:val="0"/><w:pBdr><w:top w:val="single" w:sz="6" w:space="5" w:color="1F2A44"/></w:pBdr><w:tabs><w:tab w:pos="9346" w:val="right"/></w:tabs><w:snapToGrid w:val="0"/><w:spacing w:before="100" w:after="0" w:line="240" w:lineRule="auto"/><w:ind w:left="0" w:right="0" w:firstLine="0"/><w:contextualSpacing w:val="0"/><w:jc w:val="left"/><w:rPr><w:rFonts w:ascii="Calibri" w:hAnsi="Calibri" w:cs="Calibri" w:eastAsia="Calibri"/><w:sz w:val="18"/><w:szCs w:val="18"/></w:rPr></w:pPr><w:r><w:rPr><w:rFonts w:ascii="Calibri" w:hAnsi="Calibri" w:cs="Calibri" w:eastAsia="Calibri"/><w:b w:val="0"/><w:i w:val="0"/><w:color w:val="404040"/><w:sz w:val="18"/><w:szCs w:val="18"/></w:rPr><w:t>Tejas S. Kapadia</w:t></w:r><w:r><w:rPr><w:rFonts w:ascii="Calibri" w:hAnsi="Calibri" w:cs="Calibri" w:eastAsia="Calibri"/><w:b w:val="0"/><w:i w:val="0"/><w:color w:val="404040"/><w:sz w:val="18"/><w:szCs w:val="18"/><w:vertAlign w:val="superscript"/></w:rPr><w:t>*</w:t></w:r><w:r><w:rPr><w:color w:val="404040"/><w:sz w:val="18"/><w:szCs w:val="18"/><w:vertAlign w:val="superscript"/></w:rPr><w:sym w:font="Wingdings" w:char="F074"/></w:r><w:r><w:rPr><w:rFonts w:ascii="Calibri" w:hAnsi="Calibri" w:cs="Calibri" w:eastAsia="Calibri"/><w:b w:val="0"/><w:i w:val="0"/><w:sz w:val="18"/><w:szCs w:val="18"/></w:rPr><w:tab/></w:r><w:r><w:rPr><w:rFonts w:ascii="Calibri" w:hAnsi="Calibri" w:cs="Calibri" w:eastAsia="Calibri"/><w:b w:val="0"/><w:i w:val="0"/><w:color w:val="404040"/><w:sz w:val="18"/><w:szCs w:val="18"/><w:vertAlign w:val="superscript"/></w:rPr><w:t>*</w:t></w:r><w:r><w:rPr><w:rFonts w:ascii="Calibri" w:hAnsi="Calibri" w:cs="Calibri" w:eastAsia="Calibri"/><w:b w:val="0"/><w:i w:val="0"/><w:color w:val="404040"/><w:sz w:val="18"/><w:szCs w:val="18"/></w:rPr><w:t>Licensed in NJ, NY &amp; NJ Federal Bar</w:t></w:r></w:p><w:p><w:pPr><w:keepNext w:val="0"/><w:widowControl w:val="0"/><w:tabs><w:tab w:pos="9346" w:val="right"/></w:tabs><w:snapToGrid w:val="0"/><w:spacing w:before="0" w:after="440" w:line="240" w:lineRule="auto"/><w:ind w:left="0" w:right="0" w:firstLine="0"/><w:contextualSpacing w:val="0"/><w:jc w:val="left"/><w:rPr><w:rFonts w:ascii="Calibri" w:hAnsi="Calibri" w:cs="Calibri" w:eastAsia="Calibri"/><w:sz w:val="18"/><w:szCs w:val="18"/></w:rPr></w:pPr><w:r><w:rPr><w:rFonts w:ascii="Calibri" w:hAnsi="Calibri" w:cs="Calibri" w:eastAsia="Calibri"/><w:b w:val="0"/><w:i w:val="0"/><w:color w:val="404040"/><w:sz w:val="18"/><w:szCs w:val="18"/></w:rPr><w:t>Michelle A. Ali</w:t></w:r><w:r><w:rPr><w:rFonts w:ascii="Calibri" w:hAnsi="Calibri" w:cs="Calibri" w:eastAsia="Calibri"/><w:b w:val="0"/><w:i w:val="0"/><w:color w:val="404040"/><w:sz w:val="18"/><w:szCs w:val="18"/><w:vertAlign w:val="superscript"/></w:rPr><w:t>*</w:t></w:r><w:r><w:rPr><w:rFonts w:ascii="Calibri" w:hAnsi="Calibri" w:cs="Calibri" w:eastAsia="Calibri"/><w:b w:val="0"/><w:i w:val="0"/><w:sz w:val="18"/><w:szCs w:val="18"/></w:rPr><w:tab/></w:r><w:r><w:rPr><w:color w:val="404040"/><w:sz w:val="18"/><w:szCs w:val="18"/><w:vertAlign w:val="superscript"/></w:rPr><w:sym w:font="Wingdings" w:char="F074"/></w:r><w:r><w:rPr><w:rFonts w:ascii="Calibri" w:hAnsi="Calibri" w:cs="Calibri" w:eastAsia="Calibri"/><w:b w:val="0"/><w:i w:val="0"/><w:color w:val="404040"/><w:sz w:val="18"/><w:szCs w:val="18"/></w:rPr><w:t>Enrolled Agent with the IRS</w:t></w:r></w:p></w:hdr>`, "rels": '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/kapadia_lh_logo1.png"/><Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink" Target="mailto:tejas@kapadialaw.com" TargetMode="External"/><Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink" Target="mailto:michelle@kapadialaw.com" TargetMode="External"/></Relationships>' }, "continuation": { "xml": `<?xml version='1.0' encoding='UTF-8' standalone='yes'?>
<w:hdr xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math" xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" xmlns:mo="http://schemas.microsoft.com/office/mac/office/2008/main" xmlns:mv="urn:schemas-microsoft-com:mac:vml" xmlns:o="urn:schemas-microsoft-com:office:office" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:v="urn:schemas-microsoft-com:vml" xmlns:w10="http://schemas.microsoft.com/office/word" xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml" xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:wne="http://schemas.microsoft.com/office/word/2006/wordml" xmlns:wp14="http://schemas.microsoft.com/office/word/2010/wordprocessingDrawing" xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" xmlns:wpc="http://schemas.microsoft.com/office/word/2010/wordprocessingCanvas" xmlns:wpg="http://schemas.microsoft.com/office/word/2010/wordprocessingGroup" xmlns:wpi="http://schemas.microsoft.com/office/word/2010/wordprocessingInk" xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape" mc:Ignorable="w14 wp14"><w:p><w:pPr><w:keepNext w:val="0"/><w:widowControl w:val="0"/><w:pBdr><w:bottom w:val="single" w:sz="6" w:space="3" w:color="1F2A44"/></w:pBdr><w:tabs><w:tab w:pos="9346" w:val="right"/></w:tabs><w:snapToGrid w:val="0"/><w:spacing w:before="0" w:after="440" w:line="240" w:lineRule="auto"/><w:ind w:left="0" w:right="0" w:firstLine="0"/><w:contextualSpacing w:val="0"/><w:jc w:val="left"/><w:rPr><w:rFonts w:ascii="Calibri" w:hAnsi="Calibri" w:cs="Calibri" w:eastAsia="Calibri"/><w:sz w:val="16"/><w:szCs w:val="16"/></w:rPr></w:pPr><w:r><w:rPr><w:rFonts w:ascii="Calibri" w:hAnsi="Calibri" w:cs="Calibri" w:eastAsia="Calibri"/><w:b/><w:i w:val="0"/><w:color w:val="1F2A44"/><w:spacing w:val="20"/><w:sz w:val="16"/><w:szCs w:val="16"/></w:rPr><w:t>LAW OFFICES OF TEJAS S. KAPADIA PC</w:t></w:r><w:r><w:rPr><w:rFonts w:ascii="Times New Roman" w:hAnsi="Times New Roman" w:cs="Times New Roman" w:eastAsia="Times New Roman"/><w:b w:val="0"/><w:i w:val="0"/><w:sz w:val="16"/><w:szCs w:val="16"/></w:rPr><w:tab/></w:r><w:r><w:rPr><w:rFonts w:ascii="Calibri" w:hAnsi="Calibri" w:cs="Calibri" w:eastAsia="Calibri"/><w:b w:val="0"/><w:i w:val="0"/><w:color w:val="404040"/><w:sz w:val="16"/><w:szCs w:val="16"/></w:rPr><w:t xml:space="preserve">Page </w:t></w:r><w:r><w:rPr><w:rFonts w:ascii="Calibri" w:hAnsi="Calibri" w:cs="Calibri" w:eastAsia="Calibri"/><w:b w:val="0"/><w:color w:val="404040"/><w:sz w:val="16"/><w:szCs w:val="16"/></w:rPr><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:rPr><w:rFonts w:ascii="Calibri" w:hAnsi="Calibri" w:cs="Calibri" w:eastAsia="Calibri"/><w:b w:val="0"/><w:color w:val="404040"/><w:sz w:val="16"/><w:szCs w:val="16"/></w:rPr><w:instrText xml:space="preserve"> PAGE </w:instrText></w:r><w:r><w:rPr><w:rFonts w:ascii="Calibri" w:hAnsi="Calibri" w:cs="Calibri" w:eastAsia="Calibri"/><w:b w:val="0"/><w:color w:val="404040"/><w:sz w:val="16"/><w:szCs w:val="16"/></w:rPr><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:rPr><w:rFonts w:ascii="Calibri" w:hAnsi="Calibri" w:cs="Calibri" w:eastAsia="Calibri"/><w:b w:val="0"/><w:color w:val="404040"/><w:sz w:val="16"/><w:szCs w:val="16"/></w:rPr><w:t>2</w:t></w:r><w:r><w:rPr><w:rFonts w:ascii="Calibri" w:hAnsi="Calibri" w:cs="Calibri" w:eastAsia="Calibri"/><w:b w:val="0"/><w:color w:val="404040"/><w:sz w:val="16"/><w:szCs w:val="16"/></w:rPr><w:fldChar w:fldCharType="end"/></w:r></w:p></w:hdr>
`, "ooxml": '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<pkg:package xmlns:pkg="http://schemas.microsoft.com/office/2006/xmlPackage">\n<pkg:part pkg:name="/_rels/.rels" pkg:contentType="application/vnd.openxmlformats-package.relationships+xml" pkg:padding="512"><pkg:xmlData>\n<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">\n  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>\n</Relationships>\n</pkg:xmlData></pkg:part>\n<pkg:part pkg:name="/word/_rels/document.xml.rels" pkg:contentType="application/vnd.openxmlformats-package.relationships+xml" pkg:padding="256"><pkg:xmlData>\n<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">\n  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>\n  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/fontTable" Target="fontTable.xml"/>\n  <Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/settings" Target="settings.xml"/>\n</Relationships>\n</pkg:xmlData></pkg:part>\n<pkg:part pkg:name="/word/document.xml" pkg:contentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"><pkg:xmlData>\n<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture">\n  <w:body>\n<w:p><w:pPr><w:keepNext w:val="0"/><w:widowControl w:val="0"/><w:pBdr><w:bottom w:val="single" w:sz="6" w:space="3" w:color="1F2A44"/></w:pBdr><w:tabs><w:tab w:pos="9346" w:val="right"/></w:tabs><w:snapToGrid w:val="0"/><w:spacing w:before="0" w:after="440" w:line="240" w:lineRule="auto"/><w:ind w:left="0" w:right="0" w:firstLine="0"/><w:contextualSpacing w:val="0"/><w:jc w:val="left"/><w:rPr><w:rFonts w:ascii="Calibri" w:hAnsi="Calibri" w:cs="Calibri" w:eastAsia="Calibri"/><w:sz w:val="16"/><w:szCs w:val="16"/></w:rPr></w:pPr><w:r><w:rPr><w:rFonts w:ascii="Calibri" w:hAnsi="Calibri" w:cs="Calibri" w:eastAsia="Calibri"/><w:b/><w:i w:val="0"/><w:color w:val="1F2A44"/><w:spacing w:val="20"/><w:sz w:val="16"/><w:szCs w:val="16"/></w:rPr><w:t>LAW OFFICES OF TEJAS S. KAPADIA PC</w:t></w:r><w:r><w:rPr><w:rFonts w:ascii="Times New Roman" w:hAnsi="Times New Roman" w:cs="Times New Roman" w:eastAsia="Times New Roman"/><w:b w:val="0"/><w:i w:val="0"/><w:sz w:val="16"/><w:szCs w:val="16"/></w:rPr><w:tab/></w:r><w:r><w:rPr><w:rFonts w:ascii="Calibri" w:hAnsi="Calibri" w:cs="Calibri" w:eastAsia="Calibri"/><w:b w:val="0"/><w:i w:val="0"/><w:color w:val="404040"/><w:sz w:val="16"/><w:szCs w:val="16"/></w:rPr><w:t xml:space="preserve">Page </w:t></w:r><w:r><w:rPr><w:rFonts w:ascii="Calibri" w:hAnsi="Calibri" w:cs="Calibri" w:eastAsia="Calibri"/><w:b w:val="0"/><w:color w:val="404040"/><w:sz w:val="16"/><w:szCs w:val="16"/></w:rPr><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:rPr><w:rFonts w:ascii="Calibri" w:hAnsi="Calibri" w:cs="Calibri" w:eastAsia="Calibri"/><w:b w:val="0"/><w:color w:val="404040"/><w:sz w:val="16"/><w:szCs w:val="16"/></w:rPr><w:instrText xml:space="preserve"> PAGE </w:instrText></w:r><w:r><w:rPr><w:rFonts w:ascii="Calibri" w:hAnsi="Calibri" w:cs="Calibri" w:eastAsia="Calibri"/><w:b w:val="0"/><w:color w:val="404040"/><w:sz w:val="16"/><w:szCs w:val="16"/></w:rPr><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:rPr><w:rFonts w:ascii="Calibri" w:hAnsi="Calibri" w:cs="Calibri" w:eastAsia="Calibri"/><w:b w:val="0"/><w:color w:val="404040"/><w:sz w:val="16"/><w:szCs w:val="16"/></w:rPr><w:t>2</w:t></w:r><w:r><w:rPr><w:rFonts w:ascii="Calibri" w:hAnsi="Calibri" w:cs="Calibri" w:eastAsia="Calibri"/><w:b w:val="0"/><w:color w:val="404040"/><w:sz w:val="16"/><w:szCs w:val="16"/></w:rPr><w:fldChar w:fldCharType="end"/></w:r></w:p>\n    <w:sectPr>\n      <w:pgSz w:w="12240" w:h="15840" w:orient="portrait"/>\n      <w:pgMar w:top="1094" w:right="1267" w:bottom="1008" w:left="1267" w:header="518" w:footer="490" w:gutter="0"/>\n    </w:sectPr>\n  </w:body>\n</w:document>\n</pkg:xmlData></pkg:part>\n<pkg:part pkg:name="/word/styles.xml" pkg:contentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"><pkg:xmlData>\n<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">\n  <w:docDefaults>\n    <w:rPrDefault>\n      <w:rPr>\n        <w:rFonts w:ascii="Calibri" w:hAnsi="Calibri" w:cs="Calibri"/>\n        <w:sz w:val="22"/>\n        <w:szCs w:val="22"/>\n      </w:rPr>\n    </w:rPrDefault>\n    <w:pPrDefault>\n      <w:pPr>\n        <w:spacing w:after="0" w:line="240" w:lineRule="auto"/>\n      </w:pPr>\n    </w:pPrDefault>\n  </w:docDefaults>\n  <w:style w:type="paragraph" w:default="1" w:styleId="Normal">\n    <w:name w:val="Normal"/>\n    <w:qFormat/>\n  </w:style>\n  <w:style w:type="character" w:styleId="Hyperlink">\n    <w:name w:val="Hyperlink"/>\n    <w:rPr>\n      <w:color w:val="404040"/>\n      <w:u w:val="none"/>\n    </w:rPr>\n  </w:style>\n</w:styles>\n</pkg:xmlData></pkg:part>\n<pkg:part pkg:name="/word/fontTable.xml" pkg:contentType="application/vnd.openxmlformats-officedocument.wordprocessingml.fontTable+xml"><pkg:xmlData>\n<w:fonts xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">\n  <w:font w:name="Calibri"><w:charset w:val="00"/><w:family w:val="swiss"/><w:pitch w:val="variable"/></w:font>\n  <w:font w:name="Times New Roman"><w:charset w:val="00"/><w:family w:val="roman"/><w:pitch w:val="variable"/></w:font>\n  <w:font w:name="Wingdings"><w:charset w:val="02"/><w:family w:val="auto"/><w:pitch w:val="variable"/></w:font>\n</w:fonts>\n</pkg:xmlData></pkg:part>\n<pkg:part pkg:name="/word/settings.xml" pkg:contentType="application/vnd.openxmlformats-officedocument.wordprocessingml.settings+xml"><pkg:xmlData>\n<w:settings xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">\n  <w:compat>\n    <w:compatSetting w:name="compatibilityMode" w:uri="http://schemas.microsoft.com/office/word" w:val="15"/>\n  </w:compat>\n</w:settings>\n</pkg:xmlData></pkg:part>\n<pkg:part pkg:name="/[Content_Types].xml" pkg:contentType="application/xml" pkg:padding="256"><pkg:xmlData>\n<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">\n  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>\n  <Default Extension="png" ContentType="image/png"/>\n  <Default Extension="xml" ContentType="application/xml"/>\n  <Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>\n  <Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/>\n  <Override PartName="/word/fontTable.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.fontTable+xml"/>\n  <Override PartName="/word/settings.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.settings+xml"/>\n</Types>\n</pkg:xmlData></pkg:part>\n</pkg:package>\n', "base64": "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" } };

  // src/addin/entry.js
  function session() {
    if (typeof Word === "undefined" || typeof Office === "undefined") {
      throw new Error("Open this page in Word to use the letterhead.");
    }
    return createSession({ Word, Office });
  }
  async function runInsert() {
    return insertLetterhead(session(), payload);
  }
  async function runRemove() {
    return removeLetterhead(session());
  }
  return __toCommonJS(entry_exports);
})();
