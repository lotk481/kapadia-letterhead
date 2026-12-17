/**
 * Pages 2 and later use the firm's running header: the firm name on the left,
 * "Page N" on the right, and a navy line under that paragraph. The right tab
 * is page width minus both side margins minus 360 twips, so the page number
 * ends a quarter inch before the right margin (9000 at 1 inch, 9346 at the
 * template's 1267). This is not headerForLeftMargin: that helper splits on
 * the letterhead table, and this header has no table.
 */
import { isContinuationHeader, isLetterhead } from "../addin/detect.js";
import { writeZip } from "../addin/zip-read.js";

export const CONTINUATION_PART = "word/kapadiaContinuation1.xml";
export const CONTINUATION_REL_ID = "rIdKapadiaContinuation1";
/** Header style's built-in center tab. A tab character stops here if our own tab is lost. */
export const HEADER_CENTER_TAB_TWIPS = 4680;
const REL_HEADER = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/header";
const CT_HEADER = "application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml";

const enc = (s) => new TextEncoder().encode(s);
const dec = (b) => new TextDecoder().decode(b);

function firstSectPr(xml) {
  const re = /<w:sectPr\b[^>]*\/>|<w:sectPr\b[^>]*>[\s\S]*?<\/w:sectPr>/;
  const m = re.exec(xml);
  return m ? { text: m[0], index: m.index } : null;
}

export function continuationTabTwips(pageWidth, left, right) {
  const width = Number.isFinite(pageWidth) && pageWidth > 0 ? pageWidth : 12240;
  const leftTwips = Number.isFinite(left) ? left : 1440;
  const rightTwips = Number.isFinite(right) ? right : 1440;
  return width - leftTwips - rightTwips - 360;
}

/** Docx whose body is the adjusted continuation header, for insertFileFromBase64. */
export async function continuationInsertBytes(headerXml) {
  const open = headerXml.indexOf("<w:hdr");
  const openEnd = headerXml.indexOf(">", open);
  const close = headerXml.lastIndexOf("</w:hdr>");
  const inner = openEnd >= 0 && close > openEnd ? headerXml.slice(openEnd + 1, close) : headerXml;
  const sentinel =
    '<w:p><w:pPr><w:spacing w:before="0" w:after="0" w:line="20" w:lineRule="exact"/>' +
    '<w:rPr><w:sz w:val="2"/><w:szCs w:val="2"/></w:rPr></w:pPr></w:p>';
  const documentXml =
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
    '<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">' +
    "<w:body>" + inner + sentinel +
    '<w:sectPr><w:pgSz w:w="12240" w:h="15840"/></w:sectPr></w:body></w:document>';
  const types =
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
    '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">' +
    '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>' +
    '<Default Extension="xml" ContentType="application/xml"/>' +
    '<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>' +
    "</Types>";
  const rels =
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
    '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
    '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>' +
    "</Relationships>";
  return writeZip([
    { name: "[Content_Types].xml", data: enc(types) },
    { name: "_rels/.rels", data: enc(rels) },
    { name: "word/document.xml", data: enc(documentXml) },
  ]);
}

/**
 * @param {string} xml continuation header (or the flat-OPC body that contains it)
 * @param {{ pageWidth?: number, left?: number, right?: number }} [page] twips
 */
export function continuationHeaderXml(xml, page) {
  const tab = continuationTabTwips(page && page.pageWidth, page && page.left, page && page.right);
  const tabs =
    '<w:tabs><w:tab w:val="clear" w:pos="' +
    HEADER_CENTER_TAB_TWIPS +
    '"/><w:tab w:pos="' +
    tab +
    '" w:val="right"/></w:tabs>';
  if (!xml.includes("<w:tabs>")) return xml;
  return xml.replace(/<w:tabs>[\s\S]*?<\/w:tabs>/, tabs);
}

export function firstSectionPageBox(documentXml) {
  const found = firstSectPr(documentXml);
  if (!found) return { pageWidth: NaN, left: NaN, right: NaN };
  const width = found.text.match(/<w:pgSz\b[^>]*\bw:w="(\d+)"/);
  const left = found.text.match(/<w:pgMar\b[^>]*\bw:left="(-?\d+)"/);
  const right = found.text.match(/<w:pgMar\b[^>]*\bw:right="(-?\d+)"/);
  return {
    pageWidth: width ? Number(width[1]) : NaN,
    left: left ? Number(left[1]) : NaN,
    right: right ? Number(right[1]) : NaN,
  };
}

/** Visible text plus field instructions, for empty / ours / someone else's. */
export function headerTextForDetect(xml) {
  const parts = [];
  const re = /<w:(?:t|instrText)\b[^>]*>([^<]*)<\/w:(?:t|instrText)>/g;
  let match;
  while ((match = re.exec(xml))) {
    parts.push(match[1].replace(/&amp;/g, "&").replace(/&lt;/g, "<").replace(/&gt;/g, ">"));
  }
  return parts.join(" ");
}

export function headerXmlIsEmpty(xml) {
  if (!xml) return true;
  // Word on the web's blank header is a 3-column table with no text. The table
  // itself is not content. A drawing, picture, object, or field is.
  if (/<w:(?:drawing|pict|object|fldSimple|fldChar)\b/.test(xml)) return false;
  return headerTextForDetect(xml).trim() === "";
}

/** Empty, this continuation header, or this firm's page-1 letterhead. */
export function defaultHeaderIsReplaceable(xml) {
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

/**
 * Writes the continuation header into the first section's default header when
 * that header is empty or already ours. A header with other text is left as it
 * is. Footers are not touched. A second call overwrites the same part.
 */
export function installContinuationHeader(documentXml, relsXml, typesXml, byName, continuationXml) {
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
        typesXml: addContentType(typesXml, target),
      };
    }
    set(CONTINUATION_PART, headerXml);
    return {
      documentXml,
      relsXml: addRelationship(relsXml, existingId, "kapadiaContinuation1.xml"),
      typesXml: addContentType(typesXml, CONTINUATION_PART),
    };
  }

  set(CONTINUATION_PART, headerXml);
  return {
    documentXml: withDefaultHeaderRef(documentXml, CONTINUATION_REL_ID),
    relsXml: addRelationship(relsXml, CONTINUATION_REL_ID, "kapadiaContinuation1.xml"),
    typesXml: addContentType(typesXml, CONTINUATION_PART),
  };
}
