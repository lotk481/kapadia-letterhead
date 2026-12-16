import { readZipDocumentXml, replaceZipEntry } from "../addin/zip-read.js";

/**
 * The firm's first-page header starts 518 twips (0.36 in) from the top of the
 * page and 1267 twips (0.88 in) from the left edge. Word on the web cannot
 * turn on Different First Page, so the same markup inserted in the body would
 * start at the top margin instead. Anchoring one table to the page keeps the
 * logo, rule, attorney lines, and the following date on those coordinates,
 * whatever the document's margins are. Page 2 is ordinary body text.
 */
export const WEB_PAGE_LEFT_TWIPS = 1267;
export const WEB_HEADER_TOP_TWIPS = 518;

function documentOpenTag(documentXml) {
  const open = documentXml.match(/<w:document\b[^>]*>/);
  return open ? open[0] : '<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">';
}

/**
 * Moves the letterhead table onto the page and puts the attorney lines in
 * that same table, so the rule travels with them.
 * @param {string} documentXml
 */
export function documentXmlForWeb(documentXml) {
  if (documentXml.includes("w:tblpPr")) return documentXml;
  const body = documentXml.match(/<w:body>([\s\S]*?)<w:sectPr/);
  const sect = documentXml.match(/<w:sectPr[\s\S]*<\/w:sectPr>/);
  if (!body || !sect) return documentXml;
  const inner = body[1];
  const tableEnd = inner.indexOf("</w:tbl>");
  if (tableEnd < 0 || !inner.includes("<w:tblPr>")) return documentXml;
  const table = inner.slice(0, tableEnd + "</w:tbl>".length);
  const rest = inner.slice(tableEnd + "</w:tbl>".length).trim();
  const row =
    '<w:tr><w:tc><w:tcPr><w:tcW w:w="9706" w:type="dxa"/><w:gridSpan w:val="3"/></w:tcPr>' +
    rest +
    "</w:tc></w:tr>";
  const floated =
    table.slice(0, -"</w:tbl>".length).replace(
      "<w:tblPr>",
      `<w:tblPr><w:tblpPr w:horzAnchor="page" w:vertAnchor="page" w:tblpX="${WEB_PAGE_LEFT_TWIPS}" w:tblpY="${WEB_HEADER_TOP_TWIPS}" w:leftFromText="0" w:rightFromText="0" w:topFromText="0" w:bottomFromText="0"/>`
    ) +
    row +
    "</w:tbl>";
  const declaration = documentXml.startsWith("<?xml")
    ? documentXml.slice(0, documentXml.indexOf("?>") + 2) + "\n"
    : "";
  return `${declaration}${documentOpenTag(documentXml)}<w:body>${floated}${sect[0]}</w:body></w:document>`;
}

export function ooxmlForWeb(ooxml) {
  const part = ooxml.match(
    /(<pkg:part pkg:name="\/word\/document.xml"[\s\S]*?<pkg:xmlData>)([\s\S]*?)(<\/pkg:xmlData>)/
  );
  if (!part) throw new Error("Letterhead package is missing document.xml.");
  const xml = documentXmlForWeb(part[2]).replace(/^\s*<\?xml[^?]*\?>/, "");
  return ooxml.slice(0, part.index) + part[1] + xml + part[3] + ooxml.slice(part.index + part[0].length);
}

function bytesToBase64(bytes) {
  let bin = "";
  const step = 0x8000;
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

export async function base64ForWeb(base64) {
  const bytes = base64ToBytes(base64);
  const xml = documentXmlForWeb(await readZipDocumentXml(bytes));
  const next = await replaceZipEntry(bytes, "word/document.xml", xml);
  return bytesToBase64(next);
}

/** Body-insert packages. The header package is left unchanged for desktop Word. */
export async function layoutBodyForWeb(payload) {
  const [ooxml, base64] = await Promise.all([
    Promise.resolve(ooxmlForWeb(payload.ooxml)),
    base64ForWeb(payload.base64),
  ]);
  return { ooxml, base64 };
}
