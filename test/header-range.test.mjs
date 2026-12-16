import assert from "node:assert/strict";
import { readFileSync } from "node:fs";
import { dirname, resolve } from "node:path";
import { fileURLToPath } from "node:url";
import test from "node:test";
import { buildInsertPayload } from "../src/letterhead/package.mjs";
import { ooxmlForHeaderRange, styleParagraphs, SENTINEL_PARAGRAPH } from "../src/letterhead/header-range.mjs";

const root = resolve(dirname(fileURLToPath(import.meta.url)), "..");
const source = {
  headerXml: readFileSync(resolve(root, "src/letterhead/source/header2.xml"), "utf8"),
  headerRels: readFileSync(resolve(root, "src/letterhead/source/header2.xml.rels"), "utf8"),
  logo: readFileSync(resolve(root, "src/letterhead/source/logo.png")),
};
const payload = buildInsertPayload(source);
const docPart = (o) => o.slice(o.indexOf('pkg:name="/word/document.xml"'), o.indexOf('pkg:name="/word/styles.xml"'));
const stylesPart = (o) => o.slice(o.indexOf('pkg:name="/word/styles.xml"'), o.indexOf('pkg:name="/word/fontTable.xml"'));

test("every header paragraph gets the imported letterhead style", () => {
  const doc = docPart(ooxmlForHeaderRange(payload.ooxml, 1440));
  const paragraphs = doc.match(/<w:p>/g).length;
  assert.equal(doc.match(/<w:p><w:pPr><w:pStyle w:val="KapadiaLetterhead"\/>/g).length, paragraphs);
  assert.ok(doc.includes(SENTINEL_PARAGRAPH + "<w:sectPr"));
});

test("source defaults differ from the explicit letterhead spacing, and the style carries it", () => {
  const styles = stylesPart(ooxmlForHeaderRange(payload.ooxml, 1440));
  assert.ok(styles.includes('<w:pPrDefault><w:pPr><w:spacing w:after="160" w:line="259" w:lineRule="auto"/>'));
  assert.ok(/w:styleId="KapadiaLetterhead">[\s\S]*w:after="0" w:line="240"/.test(styles));
});

test("a 1 inch margin indents the table and gives the license line the template gap", () => {
  const doc = docPart(ooxmlForHeaderRange(payload.ooxml, 1440));
  assert.equal(doc.includes("tblpPr"), false);
  assert.ok(doc.includes('<w:jc w:val="left"/><w:tblInd w:w="-173" w:type="dxa"/>'));
  assert.equal(doc.match(/<w:tab w:pos="9173" w:val="right"\/>/g).length, 2);
  assert.ok(doc.includes('<w:ind w:left="-173" w:right="-173" w:firstLine="0"/>'));
  assert.ok(doc.includes("<w:pBdr>"));
  assert.ok(doc.includes("Licensed in NJ, NY &amp; NJ Federal Bar"));
});

test("template margins keep the original tab and indents", () => {
  const doc = docPart(ooxmlForHeaderRange(payload.ooxml, 1267));
  assert.equal(doc.match(/<w:tab w:pos="9346" w:val="right"\/>/g).length, 2);
});

test("styling is idempotent and the body payload is untouched", () => {
  const once = ooxmlForHeaderRange(payload.ooxml, 1440);
  assert.equal(ooxmlForHeaderRange(once, 1440).includes("tblpPr"), false);
  assert.equal(styleParagraphs(styleParagraphs("<w:p><w:r/></w:p>")), '<w:p><w:pPr><w:pStyle w:val="KapadiaLetterhead"/></w:pPr><w:r/></w:p>');
  assert.equal(payload.ooxml.includes("KapadiaLetterhead"), false);
});

test("the rule stays on the first attorney paragraph", () => {
  const doc = docPart(ooxmlForHeaderRange(payload.ooxml, 1440));
  const after = doc.slice(doc.indexOf("</w:tbl>"));
  assert.ok(after.includes("<w:pBdr>"));
  assert.ok(after.includes('w:before="100"'));
  assert.ok(after.includes("Licensed in NJ, NY &amp; NJ Federal Bar"));
});
