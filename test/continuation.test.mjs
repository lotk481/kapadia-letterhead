import assert from "node:assert/strict";
import { execFileSync } from "node:child_process";
import { existsSync, mkdtempSync, readFileSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { dirname, resolve } from "node:path";
import { fileURLToPath } from "node:url";
import test from "node:test";
import { insertLetterhead, removeLetterhead } from "../src/addin/apply.js";
import { createSession } from "../src/addin/word.js";
import { readAllEntries, writeZip } from "../src/addin/zip-read.js";
import {
  CONTINUATION_PART,
  continuationHeaderXml,
  continuationTabTwips,
  defaultHeaderIsReplaceable,
  headerXmlIsEmpty,
  installContinuationHeader,
} from "../src/letterhead/continuation.mjs";
import { addFirstPageLetterhead } from "../src/letterhead/first-page-header.mjs";
import { ooxmlForContinuationRange } from "../src/letterhead/header-range.mjs";
import { buildContinuationPayload, buildInsertPayload, buildSampleLetter } from "../src/letterhead/package.mjs";
import { webLetter } from "./web-letter.mjs";

const root = resolve(dirname(fileURLToPath(import.meta.url)), "..");
const source = {
  headerXml: readFileSync(resolve(root, "src/letterhead/source/header2.xml"), "utf8"),
  headerRels: readFileSync(resolve(root, "src/letterhead/source/header2.xml.rels"), "utf8"),
  logo: readFileSync(resolve(root, "src/letterhead/source/logo.png")),
  continuationXml: readFileSync(resolve(root, "src/letterhead/source/header1.xml"), "utf8"),
};
const continuation = buildContinuationPayload(source.continuationXml);
const payload = {
  ooxml: "<unused/>",
  base64: "UEs=",
  header: { xml: source.headerXml, rels: source.headerRels },
  continuation,
};

function has(cmd) {
  return (process.env.PATH || "").split(":").some((dir) => dir && existsSync(`${dir}/${cmd}`));
}

async function parts(bytes) {
  const out = {};
  for (const entry of await readAllEntries(bytes)) {
    out[entry.name] = entry.name.endsWith(".png") ? entry.data : new TextDecoder().decode(entry.data);
  }
  return out;
}

test("the right tab ends a quarter inch before the right margin", () => {
  assert.equal(continuationTabTwips(12240, 1440, 1440), 9000);
  assert.equal(continuationTabTwips(12240, 1267, 1267), 9346);
  const oneInch = continuationHeaderXml(source.continuationXml, { pageWidth: 12240, left: 1440, right: 1440 });
  const template = continuationHeaderXml(source.continuationXml, { pageWidth: 12240, left: 1267, right: 1267 });
  assert.ok(oneInch.includes('<w:tab w:val="clear" w:pos="4680"/><w:tab w:pos="9000" w:val="right"/>'));
  assert.equal(oneInch.includes('w:pos="9346"'), false);
  assert.ok(template.includes('<w:tab w:pos="9346" w:val="right"/>'));
  assert.equal(template.includes("</w:tbl>"), false);
});

test("an empty header, our continuation header, and the page-1 letterhead can be replaced", () => {
  assert.equal(headerXmlIsEmpty('<w:hdr xmlns:w="x"><w:p><w:pPr><w:pStyle w:val="Header"/></w:pPr></w:p></w:hdr>'), true);
  assert.equal(defaultHeaderIsReplaceable(source.continuationXml), true);
  assert.equal(defaultHeaderIsReplaceable(source.headerXml), true);
  assert.equal(defaultHeaderIsReplaceable('<w:hdr xmlns:w="x"><w:p><w:r><w:t>CONFIDENTIAL DRAFT</w:t></w:r></w:p></w:hdr>'), false);
});

const WEB_BLANK_HEADER_TABLE =
  '<w:tbl><w:tblPr><w:tblW w:w="0" w:type="auto" /><w:tblLook w:val="06A0" w:firstRow="1" w:lastRow="0" w:firstColumn="1" w:lastColumn="0" w:noHBand="1" w:noVBand="1" /></w:tblPr><w:tblGrid><w:gridCol w:w="3120" /><w:gridCol w:w="3120" /><w:gridCol w:w="3120" /></w:tblGrid><w:tr><w:trPr><w:trHeight w:val="300" /></w:trPr><w:tc><w:tcPr><w:tcW w:w="3120" w:type="dxa" /></w:tcPr><w:p><w:pPr><w:pStyle w:val="Header" /><w:ind w:left="-115" /></w:pPr></w:p></w:tc><w:tc><w:tcPr><w:tcW w:w="3120" w:type="dxa" /></w:tcPr><w:p><w:pPr><w:pStyle w:val="Header" /><w:jc w:val="center" /></w:pPr></w:p></w:tc><w:tc><w:tcPr><w:tcW w:w="3120" w:type="dxa" /></w:tcPr><w:p><w:pPr><w:pStyle w:val="Header" /><w:ind w:right="-115" /><w:jc w:val="right" /></w:pPr></w:p></w:tc></w:tr></w:tbl><w:p><w:pPr><w:pStyle w:val="Header" /></w:pPr></w:p>';

function headerDocument(inner) {
  return '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:hdr xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">' + inner + "</w:hdr>";
}

test("Word on the web's blank 3-column header table is replaced, and a table with content is kept", () => {
  const blank = headerDocument(WEB_BLANK_HEADER_TABLE);
  const withText = headerDocument(WEB_BLANK_HEADER_TABLE.replace("</w:p></w:tc>", '<w:r><w:t>Keep this</w:t></w:r></w:p></w:tc>'));
  const withDrawing = headerDocument(WEB_BLANK_HEADER_TABLE.replace("</w:p></w:tc>", "<w:r><w:drawing/></w:r></w:p></w:tc>"));
  const withField = headerDocument(WEB_BLANK_HEADER_TABLE.replace("</w:p></w:tc>", '<w:r><w:fldChar w:fldCharType="begin"/></w:r></w:p></w:tc>'));
  assert.equal(headerXmlIsEmpty(blank), true);
  assert.equal(headerXmlIsEmpty(withText), false);
  assert.equal(headerXmlIsEmpty(withDrawing), false);
  assert.equal(headerXmlIsEmpty(withField), false);
  assert.equal(headerXmlIsEmpty(headerDocument(WEB_BLANK_HEADER_TABLE + '<w:fldSimple w:instr=" PAGE "/>')), false);

  const documentXml =
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
    '<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">' +
    "<w:body><w:p><w:r><w:t>Dear Client:</w:t></w:r></w:p>" +
    '<w:sectPr><w:headerReference w:type="default" r:id="rIdH"/>' +
    '<w:pgSz w:w="12240" w:h="15840"/>' +
    '<w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720"/>' +
    "</w:sectPr></w:body></w:document>";
  const rels =
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
    '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
    '<Relationship Id="rIdH" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/header" Target="header1.xml"/>' +
    "</Relationships>";
  const types =
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
    '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">' +
    '<Override PartName="/word/header1.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml"/>' +
    "</Types>";
  const install = (headerXml) => {
    const byName = new Map([["word/header1.xml", { name: "word/header1.xml", data: new TextEncoder().encode(headerXml) }]]);
    const installed = installContinuationHeader(documentXml, rels, types, byName, source.continuationXml);
    return {
      header: new TextDecoder().decode(byName.get("word/header1.xml").data),
      refs: (installed.documentXml.match(/<w:headerReference\b[^>]*w:type="default"/g) || []).length,
    };
  };

  const replaced = install(blank);
  assert.equal(replaced.refs, 1);
  assert.ok(replaced.header.includes("LAW OFFICES OF TEJAS S. KAPADIA PC"));
  assert.ok(replaced.header.includes("> PAGE <"));
  assert.equal(replaced.header.includes("<w:tbl"), false);

  for (const kept of [withText, withDrawing, withField]) {
    const result = install(kept);
    assert.equal(result.header, kept);
    assert.equal(result.refs, 1);
  }
});

test("document replace writes the continuation header at 9000 and a second insert does not duplicate it", async () => {
  const once = await addFirstPageLetterhead(await webLetter(), payload.header, source.logo, {
    continuationXml: source.continuationXml,
  });
  const twice = await addFirstPageLetterhead(once, payload.header, source.logo, {
    continuationXml: source.continuationXml,
  });
  const stored = await parts(twice);
  const doc = stored["word/document.xml"];
  assert.equal(doc.match(/w:type="default"/g).length, 1);
  assert.equal(doc.match(/w:type="first"/g).length, 1);
  assert.equal(doc.match(/<w:titlePg\/>/g).length, 1);
  assert.match(doc, /w:header="518"/);
  assert.equal(doc.includes("footerReference"), false);
  assert.ok(stored[CONTINUATION_PART].includes("LAW OFFICES OF TEJAS S. KAPADIA PC"));
  assert.ok(stored[CONTINUATION_PART].includes('w:pos="9000"'));
  assert.ok(stored[CONTINUATION_PART].includes("> PAGE <"));
  assert.equal(stored[CONTINUATION_PART].includes("29 Walter Hammond Place"), false);
  assert.equal(stored["word/_rels/document.xml.rels"].match(/kapadiaContinuation1/g).length, 1);
  assert.equal(stored["[Content_Types].xml"].match(/kapadiaContinuation1/g).length, 1);
  assert.ok(doc.includes("Dear Client:"));
});

test("template margins keep the 9346 tab, an existing empty header is overwritten, and a custom one is kept", async () => {
  const enc = (s) => new TextEncoder().encode(s);
  const footer = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:ftr xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:p><w:r><w:t>Keep this footer</w:t></w:r></w:p></w:ftr>';
  const empty = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:hdr xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:p/></w:hdr>';
  const custom = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:hdr xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:p><w:r><w:t>CONFIDENTIAL DRAFT</w:t></w:r></w:p></w:hdr>';
  const base = await readAllEntries(await webLetter('<w:headerReference w:type="default" r:id="rIdH"/><w:footerReference w:type="default" r:id="rIdF"/>'));
  const withHeader = (header) => {
    const doc = new TextDecoder().decode(base.find((entry) => entry.name === "word/document.xml").data)
      .replace('w:left="1440"', 'w:left="1267"')
      .replace('w:right="1440"', 'w:right="1267"');
    return writeZip(base.filter((entry) => entry.name !== "word/document.xml" && entry.name !== "word/_rels/document.xml.rels").concat([
      { name: "word/document.xml", data: enc(doc) },
      { name: "word/_rels/document.xml.rels", data: enc('<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rIdH" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/header" Target="header1.xml"/><Relationship Id="rIdF" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/footer" Target="footer1.xml"/></Relationships>') },
      { name: "word/header1.xml", data: enc(header) },
      { name: "word/footer1.xml", data: enc(footer) },
    ]));
  };

  const replaced = await parts(await addFirstPageLetterhead(await withHeader(empty), payload.header, source.logo, {
    continuationXml: source.continuationXml,
  }));
  assert.ok(replaced["word/header1.xml"].includes('w:pos="9346"'));
  assert.equal(replaced["word/document.xml"].match(/<w:headerReference\b[^>]*w:type="default"/g).length, 1);
  assert.equal(replaced["word/document.xml"].match(/<w:footerReference\b/g).length, 1);
  assert.equal(replaced[CONTINUATION_PART], undefined);
  assert.equal(replaced["word/footer1.xml"], footer);

  const kept = await parts(await addFirstPageLetterhead(await withHeader(custom), payload.header, source.logo, {
    continuationXml: source.continuationXml,
  }));
  assert.equal(kept["word/header1.xml"], custom);
  assert.equal(kept[CONTINUATION_PART], undefined);
  assert.equal(kept["word/footer1.xml"], footer);
  assert.equal(kept["word/document.xml"].includes("Dear Client:"), true);

  const letterheadHeader = await parts(await addFirstPageLetterhead(await withHeader(source.headerXml), payload.header, source.logo, {
    continuationXml: source.continuationXml,
  }));
  assert.ok(letterheadHeader["word/header1.xml"].includes('w:pos="9346"'));
  assert.ok(letterheadHeader["word/header1.xml"].includes("> PAGE <"));
  assert.equal(letterheadHeader["word/header1.xml"].includes("29 Walter Hammond Place"), false);
  assert.equal(letterheadHeader["word/document.xml"].match(/<w:headerReference\b[^>]*w:type="default"/g).length, 1);
});

test("the direct paste clears the Header center tab and a second insert overwrites it", () => {
  const page = { pageWidth: 12240, left: 1440, right: 1440 };
  const once = ooxmlForContinuationRange(continuation.ooxml, page);
  const twice = ooxmlForContinuationRange(once, page);
  assert.equal(once, twice);
  assert.ok(once.includes('w:styleId="KapadiaContinuation"'));
  assert.ok(once.includes('<w:tab w:val="clear" w:pos="4680"/><w:tab w:pos="9000" w:val="right"/>'));
  assert.ok(once.includes('w:after="440"'));
  assert.ok(once.includes("PAGE"));
  assert.equal(once.includes('w:val="center"'), false);
  assert.equal(once.includes("29 Walter Hammond Place"), false);
  const template = ooxmlForContinuationRange(continuation.ooxml, { pageWidth: 12240, left: 1267, right: 1267 });
  assert.ok(template.includes('w:pos="9346"'));
});

test("body fallback does not write the continuation header, and remove clears both of ours", async () => {
  const headers = { FirstPage: "29 Walter Hammond Place KAPADIA", Primary: "" };
  const calls = [];
  const session = {
    async tryEnableDifferentFirstPage() { return false; },
    async peekDifferentFirstPage() { return false; },
    async headerText(kind) { return headers[kind]; },
    async clearHeader(kind) { calls.push("clear:" + kind); headers[kind] = ""; },
    async replaceHeader(kind) { calls.push("replace:" + kind); },
    async upsertBodyLetterhead() { calls.push("body"); },
    async removeBodyLetterhead() { return false; },
  };
  const inserted = await insertLetterhead(session, payload);
  assert.equal(inserted.placement, "body-first-page");
  assert.equal(calls.includes("replace:Primary"), false);
  assert.equal(headers.Primary, "");
  headers.Primary = "LAW OFFICES OF TEJAS S. KAPADIA PC Page 2";
  headers.FirstPage = "29 Walter Hammond Place KAPADIA";
  const removed = await removeLetterhead(session);
  assert.equal(removed.removed, true);
  assert.equal(headers.FirstPage, "");
  assert.equal(headers.Primary, "");
});

test("a rendered sample shows the continuation header on page 2 only", async (t) => {
  if (!has("soffice") || !has("pdftotext")) {
    t.skip("LibreOffice or poppler is not available");
    return;
  }
  const docx = buildSampleLetter(source, {
    page1: ["December 16, 2026"],
    page2: ["Page two stays plain."],
  });
  const dir = mkdtempSync(tmpdir() + "/kapadia-cont-");
  const path = resolve(dir, "letter.docx");
  writeFileSync(path, docx);
  execFileSync("soffice", ["--headless", "--norestore", "--convert-to", "pdf", "--outdir", dir, path], { stdio: "ignore" });
  const pdf = resolve(dir, "letter.pdf");
  const words = (page) => {
    const html = execFileSync("pdftotext", ["-bbox", "-f", String(page), "-l", String(page), pdf, "-"], { encoding: "utf8" });
    return [...html.matchAll(/<word xMin="([^"]+)" yMin="([^"]+)" xMax="([^"]+)" yMax="([^"]+)">([^<]*)<\/word>/g)].map((match) => ({
      x: Number(match[1]) / 72,
      right: Number(match[3]) / 72,
      y: Number(match[2]) / 72,
      text: match[5],
    }));
  };
  const page1 = words(1);
  const page2 = words(2);
  assert.ok(page1.some((word) => word.text.includes("Waldwick")));
  assert.equal(page2.some((word) => word.text.includes("Waldwick")), false);
  const firm = page2.find((word) => word.text === "LAW");
  const pageWord = page2.find((word) => word.text === "Page");
  const number = page2.find((word) => word.text === "2");
  assert.ok(firm && pageWord && number);
  assert.ok(Math.abs(firm.x - 0.88) < 0.08, "firm x " + firm.x);
  assert.ok(Math.abs(number.right - 7.37) < 0.08, "page number right " + number.right);
  assert.ok(firm.y < 0.7, "firm y " + firm.y);
});

test("Word on the web replace installs the continuation header and does not clear it afterwards", async () => {
  const letter = await webLetter();
  let replaced = null;
  const Word = {
    HeaderFooterType: { firstPage: "FirstPage", primary: "Primary" },
    InsertLocation: { replace: "Replace", start: "Start" },
    async run(cb) {
      return cb({
        document: {
          changeTrackingMode: "Off",
          load() {},
          insertFileFromBase64(b64) {
            replaced = Uint8Array.from(atob(b64), (c) => c.charCodeAt(0));
          },
          contentControls: { getByTag() { return { load() {}, items: [] }; } },
          sections: {
            getFirst() {
              return {
                pageSetup: { set differentFirstPageHeaderFooter(v) { throw new Error("WordApiDesktop only"); } },
                getHeader(type) {
                  return {
                    getRange() {
                      const text = !replaced ? "" : type === "Primary" ? "LAW OFFICES OF TEJAS S. KAPADIA PC Page 2" : "29 Walter Hammond Place KAPADIA";
                      return { load() {}, get text() { return text; }, insertOoxml() { throw new Error("header paste"); } };
                    },
                    clear() { throw new Error("cleared " + type); },
                  };
                },
              };
            },
          },
        },
        async sync() {},
      });
    },
  };
  const Office = {
    AsyncResultStatus: { Succeeded: "succeeded" },
    FileType: { Compressed: "compressed" },
    context: {
      requirements: { isSetSupported: (name, v) => name === "WordApi" && Number(v) <= 1.5 },
      document: {
        getFileAsync(type, opts, cb) {
          cb({ status: "succeeded", value: { sliceCount: 1, getSliceAsync(i, cb2) { cb2({ status: "succeeded", value: { data: Array.from(letter) } }); }, closeAsync(cb3) { cb3(); } } });
        },
      },
    },
  };
  const letterhead = buildInsertPayload(source);
  const result = await insertLetterhead(createSession({ Word, Office }), {
    ooxml: letterhead.ooxml,
    base64: letterhead.base64,
    header: payload.header,
    continuation,
  });
  assert.equal(result.method, "document-replace");
  const stored = await parts(replaced);
  assert.ok(stored[CONTINUATION_PART].includes('w:pos="9000"'));
  assert.match(stored["word/document.xml"], /w:header="518"/);
});
