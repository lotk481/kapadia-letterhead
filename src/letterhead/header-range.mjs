/**
 * Header-level placement shared by both first-page paths.
 *
 * Word on the web check (12/16/2026, kapadia.js 1.1.3, blank "Document 9"):
 * Word on the web accepted pageSetup.differentFirstPageHeaderFooter, so the
 * add-in never took the document-replace path. It inserted the flat OPC into
 * the first-page header range instead, and the saved file showed:
 *   - pgMar w:header stayed 720 (the headerDistance write was not kept);
 *   - every explicit w:spacing after="0" line="240" was dropped, because the
 *     payload's own docDefaults are the same values, so the paragraphs fell
 *     back to the letter's Normal (after 160, line 279);
 *   - the last inserted paragraph (Michelle A. Ali / Enrolled Agent) merged
 *     into the header's existing empty paragraph and took its pStyle Header
 *     (tabs at 4680 center / 9360 right), losing the 9346 right tab and the
 *     440 twips after it.
 *
 * So for the header range we: (1) carry the spacing in a paragraph style the
 * letter does not have, so Word imports it with the content; (2) add an
 * empty sentinel paragraph at the end for Word to merge into; (3) indent the
 * in-flow table and attorney lines to the template's 0.88 inch left edge.
 * A page-anchored table is not used. Word on the web did not honor that
 * anchor when the letterhead was in the body, and the same markup in the
 * header would split the rule from the attorney lines if it were ignored.
 */
import { continuationHeaderXml } from "./continuation.mjs";
import { headerForLeftMargin } from "./first-page-header.mjs";

export const LETTERHEAD_STYLE_ID = "KapadiaLetterhead";
export const LETTERHEAD_STYLE_NAME = "Kapadia Letterhead";

export const LETTERHEAD_STYLE_XML =
  '<w:style w:type="paragraph" w:customStyle="1" w:styleId="' + LETTERHEAD_STYLE_ID + '">' +
  '<w:name w:val="' + LETTERHEAD_STYLE_NAME + '"/><w:uiPriority w:val="99"/><w:semiHidden/>' +
  '<w:pPr><w:widowControl w:val="0"/><w:snapToGrid w:val="0"/>' +
  '<w:spacing w:before="0" w:after="0" w:line="240" w:lineRule="auto"/>' +
  '<w:ind w:left="0" w:right="0" w:firstLine="0"/><w:contextualSpacing w:val="0"/></w:pPr>' +
  '<w:rPr><w:rFonts w:ascii="Calibri" w:hAnsi="Calibri" w:cs="Calibri" w:eastAsia="Calibri"/>' +
  '<w:color w:val="404040"/><w:sz w:val="18"/><w:szCs w:val="18"/></w:rPr></w:style>';

/** Empty last paragraph that Word may merge into the header's own paragraph. */
export const SENTINEL_PARAGRAPH =
  '<w:p><w:pPr><w:pStyle w:val="' + LETTERHEAD_STYLE_ID + '"/>' +
  '<w:spacing w:before="0" w:after="0" w:line="20" w:lineRule="exact"/>' +
  '<w:rPr><w:sz w:val="2"/><w:szCs w:val="2"/></w:rPr></w:pPr></w:p>';

/** Gives every paragraph the named style (pStyle must come first in pPr). */
export function styleParagraphs(xml, styleId = LETTERHEAD_STYLE_ID) {
  return xml
    .replace(/<w:p>(?!<w:pPr>)/g, "<w:p><w:pPr></w:pPr>")
    .replace(/<w:p>\s*<w:pPr>(?!<w:pStyle)/g, '<w:p><w:pPr><w:pStyle w:val="' + styleId + '"/>')
    .replace(/<w:pPr><\/w:pPr>/g, "");
}

/**
 * Continuation paragraphs carry this style so Word does not fall back to
 * Header, whose first tab stop is centered at 4680.
 */
export const CONTINUATION_STYLE_ID = "KapadiaContinuation";
export const CONTINUATION_STYLE_NAME = "Kapadia Continuation";

export const CONTINUATION_STYLE_XML =
  '<w:style w:type="paragraph" w:customStyle="1" w:styleId="' + CONTINUATION_STYLE_ID + '">' +
  '<w:name w:val="' + CONTINUATION_STYLE_NAME + '"/><w:uiPriority w:val="99"/><w:semiHidden/>' +
  '<w:pPr><w:widowControl w:val="0"/><w:snapToGrid w:val="0"/>' +
  '<w:spacing w:before="0" w:after="440" w:line="240" w:lineRule="auto"/>' +
  '<w:ind w:left="0" w:right="0" w:firstLine="0"/>' +
  '<w:tabs><w:tab w:val="clear" w:pos="4680"/></w:tabs></w:pPr>' +
  '<w:rPr><w:rFonts w:ascii="Calibri" w:hAnsi="Calibri" w:cs="Calibri" w:eastAsia="Calibri"/>' +
  '<w:sz w:val="16"/><w:szCs w:val="16"/></w:rPr></w:style>';

export const CONTINUATION_SENTINEL =
  '<w:p><w:pPr><w:pStyle w:val="' + CONTINUATION_STYLE_ID + '"/>' +
  '<w:spacing w:before="0" w:after="0" w:line="20" w:lineRule="exact"/>' +
  '<w:rPr><w:sz w:val="2"/><w:szCs w:val="2"/></w:rPr></w:pPr></w:p>';

function stylesForContinuation(stylesXml) {
  let s = stylesForRange(stylesXml);
  if (!s.includes('w:styleId="' + CONTINUATION_STYLE_ID + '"')) s = s.replace("</w:styles>", CONTINUATION_STYLE_XML + "</w:styles>");
  return s;
}

function stylesForRange(stylesXml) {
  let s = stylesXml;
  // Make the source defaults differ from the explicit letterhead values, so
  // Word does not treat those values as redundant and drop them.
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

/**
 * Flat OPC for Range.insertOoxml into the first-page header.
 * leftTwips: the letter's left margin (NaN leaves the template's centering).
 */
export function ooxmlForHeaderRange(ooxml, leftTwips) {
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

/**
 * Flat OPC for Range.insertOoxml into the primary header (pages 2+).
 * page: { pageWidth, left, right } in twips. Missing values use a letter
 * page with 1 inch margins, so the right tab is 9000.
 */
export function ooxmlForContinuationRange(ooxml, page) {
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
