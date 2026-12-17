/**
 * Word for the web cannot switch on Different First Page through the API
 * (PageSetup is WordApiDesktop only), and a letterhead placed in the body
 * starts at the top margin instead of at the header distance. Floating table
 * anchors in the body are not reliably honored there either.
 *
 * This builds a copy of the open document that carries the letterhead as a
 * real first-page header (titlePg + headerReference type="first",
 * header distance 518 twips, exactly like the firm template). The add-in then
 * puts that copy back with Document.insertFileFromBase64(..., "Replace"),
 * which copies headers, footers and section properties (WordApi 1.5,
 * supported in Word on the web).
 */
import { readAllEntries, writeZip } from "../addin/zip-read.js";
import { installContinuationHeader } from "./continuation.mjs";

export const HEADER_PART = "word/kapadiaLetterhead1.xml";
export const HEADER_RELS_PART = "word/_rels/kapadiaLetterhead1.xml.rels";
export const HEADER_REL_ID = "rIdKapadiaLetterhead1";
export const LOGO_PART = "word/media/kapadia_lh_logo1.png";
/** Template left margin: the letterhead starts 0.88 in from the left edge. */
export const TEMPLATE_LEFT_TWIPS = 1267;
/** Template header distance: 0.36 in from the top edge. */
export const HEADER_DISTANCE_TWIPS = 518;

const REL_HEADER = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/header";
const CT_HEADER = "application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml";
const R_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";

const enc = (s) => new TextEncoder().encode(s);
const dec = (b) => new TextDecoder().decode(b);

/** Elements that must come after w:titlePg inside w:sectPr (ECMA-376 order). */
const AFTER_TITLEPG = ["w:textDirection", "w:bidi", "w:rtlGutter", "w:docGrid", "w:printerSettings", "w:sectPrChange"];

function firstSectPr(xml) {
  const re = /<w:sectPr\b[^>]*\/>|<w:sectPr\b[^>]*>[\s\S]*?<\/w:sectPr>/;
  const m = re.exec(xml);
  return m ? { text: m[0], index: m.index } : null;
}

export function sectPrWithFirstPageHeader(sectPr) {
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
    s = s.replace(/<w:pgMar\b[^>]*\/>/, (pg) =>
      /w:header="/.test(pg)
        ? pg.replace(/w:header="[^"]*"/, 'w:header="' + HEADER_DISTANCE_TWIPS + '"')
        : pg.replace(/\/>$/, ' w:header="' + HEADER_DISTANCE_TWIPS + '"/>')
    );
  }
  return s;
}

export function documentXmlWithFirstPageHeader(xml) {
  const found = firstSectPr(xml);
  if (!found) throw new Error("The document has no section properties.");
  let out = xml.slice(0, found.index) + sectPrWithFirstPageHeader(found.text) + xml.slice(found.index + found.text.length);
  const docOpen = out.match(/<w:document\b[^>]*>/);
  if (docOpen && !/xmlns:r=/.test(docOpen[0])) {
    out = out.replace(docOpen[0], docOpen[0].replace(/>$/, ' xmlns:r="' + R_NS + '">'));
  }
  return out;
}

export function relsWithHeader(rels) {
  let out = rels.replace(new RegExp('<Relationship\\b[^>]*Id="' + HEADER_REL_ID + '"[^>]*/>', "g"), "");
  const rel = '<Relationship Id="' + HEADER_REL_ID + '" Type="' + REL_HEADER + '" Target="kapadiaLetterhead1.xml"/>';
  return out.replace("</Relationships>", rel + "</Relationships>");
}

export function contentTypesWithHeader(types) {
  let out = types;
  if (!/<Default\b[^>]*Extension="png"/i.test(out)) {
    out = out.replace(/(<Types\b[^>]*>)/, '$1<Default Extension="png" ContentType="image/png"/>');
  }
  if (!out.includes('PartName="/' + HEADER_PART + '"')) {
    out = out.replace("</Types>", '<Override PartName="/' + HEADER_PART + '" ContentType="' + CT_HEADER + '"/></Types>');
  }
  return out;
}

/** Header rels point the logo at our own media name so nothing in the letter is overwritten. */
export function headerRelsForPackage(headerRels) {
  return headerRels.replace(/Target="media\/[^"]+\.png"/, 'Target="media/kapadia_lh_logo1.png"');
}

/**
 * The template table is 9706 twips wide and centered between 0.88 in margins.
 * In a letter with other margins, indent the table and the attorney lines to
 * the template's left edge. On a 1 inch margin the content width is 9360
 * twips and the template's right tab at 9346 is flush with that edge, so Word
 * wraps "Bar" onto its own line. The same indent widens the paragraph back to
 * the template's 9706 twips and moves the tab with it, which restores the
 * 0.25 inch gap before the right edge.
 */
export function headerForLeftMargin(headerXml, leftTwips) {
  if (!Number.isFinite(leftTwips)) return headerXml;
  const ind = TEMPLATE_LEFT_TWIPS - leftTwips;
  const split = headerXml.indexOf("</w:tbl>");
  if (split < 0) return headerXml;
  const head = headerXml.slice(0, split).replace(
    /<w:jc w:val="center"\/><w:tblInd w:w="0" w:type="dxa"\/>/,
    '<w:jc w:val="left"/><w:tblInd w:w="' + ind + '" w:type="dxa"/>'
  );
  const tail = headerXml.slice(split)
    .replace(/<w:tab w:pos="9346" w:val="right"\/>/g, '<w:tab w:pos="' + (9346 + ind) + '" w:val="right"/>')
    .replace(
      /<w:ind w:left="0" w:right="0" w:firstLine="0"\/>/g,
      '<w:ind w:left="' + ind + '" w:right="' + ind + '" w:firstLine="0"/>'
    );
  return head + tail;
}

/** Empty last header paragraph with explicit tiny height (no style needed). */
export const PLAIN_SENTINEL_PARAGRAPH =
  '<w:p><w:pPr><w:spacing w:before="0" w:after="0" w:line="20" w:lineRule="exact"/>' +
  '<w:rPr><w:sz w:val="2"/><w:szCs w:val="2"/></w:rPr></w:pPr></w:p>';

/**
 * First-page header part for the document-replace path. The section's header
 * distance is set to 518 twips separately. The table stays in the header flow
 * (Word on the web did not honor a page-anchored table) and is indented to the
 * template's 0.88 in left edge. An empty one-point paragraph is last so an
 * importer that merges the final paragraph does not merge the Michelle line.
 */
export function headerPartForPage(headerXml, leftTwips) {
  let xml = headerForLeftMargin(headerXml, leftTwips);
  if (!xml.includes(PLAIN_SENTINEL_PARAGRAPH)) xml = xml.replace(/<\/w:hdr>\s*$/, PLAIN_SENTINEL_PARAGRAPH + "</w:hdr>");
  return xml;
}

/**
 * Document.insertFileFromBase64 does not document a way to carry comments,
 * footnotes, endnotes, or tracked revisions, and Word on the web has a known
 * bug that moves content controls when a file is inserted. Refuse Replace for
 * those letters. An empty string means the package is safe to put back.
 */
export function replaceBlockedReason(entries) {
  const text = (name) => {
    const entry = entries.find((item) => item.name === name);
    return entry ? dec(entry.data) : "";
  };
  if (/<w:comment\b/.test(text("word/comments.xml"))) return "comments";
  if (hasRealNote(text("word/footnotes.xml"), "footnote")) return "footnotes";
  if (hasRealNote(text("word/endnotes.xml"), "endnote")) return "endnotes";
  for (const entry of entries) {
    if (!entry.name.startsWith("word/") || !entry.name.endsWith(".xml") || entry.name.includes("/_rels/")) continue;
    const xml = dec(entry.data);
    if (/<w:sdt\b/.test(xml)) return "content controls";
    if (/<w:(?:ins|del|moveFrom|moveTo)\b/.test(xml)) return "tracked changes";
  }
  return "";
}

function hasRealNote(xml, kind) {
  if (!xml) return false;
  const re = new RegExp('<w:' + kind + '\\b[^>]*\\bw:id="(-?\\d+)"', "g");
  for (const match of xml.matchAll(re)) {
    if (Number(match[1]) > 0) return true;
  }
  return false;
}

export function firstSectionLeftMargin(documentXml) {
  const found = firstSectPr(documentXml);
  const m = found && found.text.match(/<w:pgMar\b[^>]*\bw:left="(-?\d+)"/);
  return m ? Number(m[1]) : NaN;
}

/** Same header without mailto links, for Word builds that refuse external links on insert. */
export function headerWithoutLinks(headerXml) {
  return headerXml.replace(/<w:hyperlink\b[^>]*>/g, "").replace(/<\/w:hyperlink>/g, "");
}

/**
 * docBytes: the open document (Office.FileType.Compressed).
 * header: { xml, rels } of the firm first-page header; logo: PNG bytes.
 * options.continuationXml, when set, also writes the pages-2+ header into the
 * default header unless that header already has someone else's text.
 * Returns new docx bytes.
 */
export async function addFirstPageLetterhead(docBytes, header, logo, options = {}) {
  const entries = await readAllEntries(docBytes instanceof Uint8Array ? docBytes : new Uint8Array(docBytes));
  const byName = new Map(entries.map((e) => [e.name, e]));
  const need = ["word/document.xml", "word/_rels/document.xml.rels", "[Content_Types].xml"];
  for (const n of need) if (!byName.has(n)) throw new Error("Document package is missing " + n);
  const originalDoc = dec(byName.get("word/document.xml").data);
  let headerXml = headerPartForPage(header.xml, firstSectionLeftMargin(originalDoc));
  if (options.withoutLinks) headerXml = headerWithoutLinks(headerXml);
  const set = (name, data) => {
    const bytes = typeof data === "string" ? enc(data) : data;
    if (byName.has(name)) byName.get(name).data = bytes;
    else {
      const e = { name, data: bytes };
      entries.push(e);
      byName.set(name, e);
    }
  };
  let documentXml = documentXmlWithFirstPageHeader(originalDoc);
  let relsXml = relsWithHeader(dec(byName.get("word/_rels/document.xml.rels").data));
  let typesXml = contentTypesWithHeader(dec(byName.get("[Content_Types].xml").data));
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
