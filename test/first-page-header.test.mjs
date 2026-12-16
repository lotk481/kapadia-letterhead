import assert from "node:assert/strict";
import { readFileSync } from "node:fs";
import { dirname, resolve } from "node:path";
import { fileURLToPath } from "node:url";
import test from "node:test";
import { insertLetterhead } from "../src/addin/apply.js";
import { createSession } from "../src/addin/word.js";
import { firstSectionHasTitlePg, readAllEntries, writeZip } from "../src/addin/zip-read.js";
import { buildInsertPayload } from "../src/letterhead/package.mjs";
import { addFirstPageLetterhead, HEADER_PART, replaceBlockedReason } from "../src/letterhead/first-page-header.mjs";

const root = resolve(dirname(fileURLToPath(import.meta.url)), "..");
const source = {
  headerXml: readFileSync(resolve(root, "src/letterhead/source/header2.xml"), "utf8"),
  headerRels: readFileSync(resolve(root, "src/letterhead/source/header2.xml.rels"), "utf8"),
  logo: readFileSync(resolve(root, "src/letterhead/source/logo.png")),
};
const built = buildInsertPayload(source);
const payload = { ooxml: built.ooxml, base64: built.base64, header: { xml: source.headerXml, rels: source.headerRels } };
const W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
const R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";

/** A letter as Word on the web creates it: one section, no Different First Page. */
export async function webLetter(extraSect = "") {
  const enc = (s) => new TextEncoder().encode(s);
  const doc = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:document xmlns:w="' + W + '" xmlns:r="' + R + '"><w:body>' +
    '<w:p><w:r><w:t>December 16, 2026</w:t></w:r></w:p><w:p><w:r><w:t>Dear Client:</w:t></w:r></w:p>' +
    '<w:p><w:r><w:t>This is the first line of the letter body, to show where the text begins under the letterhead.</w:t></w:r></w:p>' +
    '<w:sectPr>' + extraSect + '<w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/><w:cols w:space="720"/><w:docGrid w:linePitch="360"/></w:sectPr></w:body></w:document>';
  return writeZip([
    { name: "[Content_Types].xml", data: enc('<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>') },
    { name: "_rels/.rels", data: enc('<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>') },
    { name: "word/document.xml", data: enc(doc) },
    { name: "word/_rels/document.xml.rels", data: enc('<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"></Relationships>') },
  ]);
}

async function parts(bytes) {
  const out = {};
  for (const e of await readAllEntries(bytes)) out[e.name] = e.name.endsWith(".png") ? e.data : new TextDecoder().decode(e.data);
  return out;
}

test("web letter gets a real first-page header at the template distance", async () => {
  const before = await webLetter();
  assert.equal(await firstSectionHasTitlePg(before), false);
  const after = await addFirstPageLetterhead(before, payload.header, source.logo);
  assert.equal(await firstSectionHasTitlePg(after), true);
  const p = await parts(after);
  const sect = p["word/document.xml"].match(/<w:sectPr[\s\S]*<\/w:sectPr>/)[0];
  assert.match(sect, /^<w:sectPr><w:headerReference w:type="first" r:id="rIdKapadiaLetterhead1"\/>/);
  assert.match(sect, /w:header="518"/);
  assert.match(sect, /<w:cols w:space="720"\/><w:titlePg\/><w:docGrid/);
  assert.ok(p[HEADER_PART].includes("29 Walter Hammond Place"));
  assert.equal(p[HEADER_PART].includes("tblpPr"), false);
  assert.ok(p[HEADER_PART].includes('<w:jc w:val="left"/><w:tblInd w:w="-173" w:type="dxa"/>'));
  assert.ok(p[HEADER_PART].includes('w:line="20" w:lineRule="exact"'));
  assert.ok(p[HEADER_PART].includes('<w:ind w:left="-173" w:right="-173" w:firstLine="0"/>'));
  assert.ok(p[HEADER_PART].includes('<w:tab w:pos="9173" w:val="right"/>'));
  assert.equal(p[HEADER_PART].includes('w:pos="9346"'), false);
  assert.ok(p["word/_rels/kapadiaLetterhead1.xml.rels"].includes('Target="media/kapadia_lh_logo1.png"'));
  assert.ok(p["word/media/kapadia_lh_logo1.png"].length > 1000);
  assert.ok(p["word/_rels/document.xml.rels"].includes('Target="kapadiaLetterhead1.xml"'));
  assert.ok(p["[Content_Types].xml"].includes('PartName="/word/kapadiaLetterhead1.xml"'));
  assert.ok(p["[Content_Types].xml"].includes('Extension="png"'));
  assert.ok(p["word/document.xml"].includes("Dear Client:"));
});

test("running it twice keeps one first-page header and one titlePg", async () => {
  const once = await addFirstPageLetterhead(await webLetter('<w:headerReference w:type="default" r:id="rId9"/>'), payload.header, source.logo);
  const twice = await addFirstPageLetterhead(once, payload.header, source.logo);
  const p = await parts(twice);
  const doc = p["word/document.xml"];
  assert.equal(doc.match(/w:type="first"/g).length, 1);
  assert.equal(doc.match(/<w:titlePg\/>/g).length, 1);
  assert.ok(doc.includes('w:type="default" r:id="rId9"'));
  assert.equal(p["word/_rels/document.xml.rels"].match(/rIdKapadiaLetterhead1/g).length, 1);
  assert.equal(p["[Content_Types].xml"].match(/kapadiaLetterhead1/g).length, 1);
});

test("Word on the web replaces the document with the first-page-header copy", async () => {
  const letter = await webLetter();
  const calls = [];
  let replaced = null;
  const Word = {
    HeaderFooterType: { firstPage: "FirstPage", primary: "Primary" },
    InsertLocation: { replace: "Replace", start: "Start" },
    async run(cb) {
      return cb({
        document: {
          changeTrackingMode: "Off",
          load() {},
          insertFileFromBase64(b64, loc, options) {
            calls.push(["doc-file", loc, options && options.importStyles, options && options.importParagraphSpacing]);
            replaced = Uint8Array.from(atob(b64), (c) => c.charCodeAt(0));
          },
          contentControls: { getByTag() { return { load() {}, items: [] }; } },
          sections: {
            getFirst() {
              return {
                pageSetup: { set differentFirstPageHeaderFooter(v) { throw new Error("WordApiDesktop only"); } },
                getHeader(type) {
                  return { getRange() { return { load() {}, text: type === "FirstPage" && replaced ? "29 Walter Hammond Place KAPADIA" : "" }; }, clear() { calls.push(["clear", type]); } };
                },
              };
            },
          },
          get body() { throw new Error("body must not be touched"); },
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
  const result = await insertLetterhead(createSession({ Word, Office }), payload);
  assert.deepEqual(result, { placement: "first-page", differentFirstPage: true, method: "document-replace" });
  assert.deepEqual(calls, [["doc-file", "Replace", true, true]]);
  assert.equal(await firstSectionHasTitlePg(replaced), true);
  const stored = await parts(replaced);
  const sect = stored["word/document.xml"].match(/<w:sectPr[\s\S]*<\/w:sectPr>/)[0];
  assert.match(sect, /w:header="518"/);
  assert.equal(stored["word/document.xml"].includes("Dear Client:"), true);
});

test("a document that already has Different First Page is pinned to the template header distance", async () => {
  const before = await webLetter("<w:titlePg/>");
  const after = await addFirstPageLetterhead(before, payload.header, source.logo);
  const doc = (await parts(after))["word/document.xml"];
  const sect = doc.match(/<w:sectPr[\s\S]*<\/w:sectPr>/)[0];
  assert.equal(sect.match(/<w:titlePg\/>/g).length, 1);
  assert.match(sect, /w:header="518"/);
  assert.equal(sect.includes('w:header="720"'), false);
});

test("replace is refused for comments, notes, revisions, and content controls", async () => {
  const base = await readAllEntries(await webLetter());
  const enc = (s) => new TextEncoder().encode(s);
  assert.equal(replaceBlockedReason(base), "");
  const withPart = (name, xml) => base.concat([{ name, data: enc(xml) }]);
  assert.equal(replaceBlockedReason(withPart("word/comments.xml", '<w:comments xmlns:w="x"><w:comment w:id="1"/></w:comments>')), "comments");
  assert.equal(
    replaceBlockedReason(withPart("word/footnotes.xml", '<w:footnotes xmlns:w="x"><w:footnote w:id="0"/><w:footnote w:id="1"><w:p/></w:footnote></w:footnotes>')),
    "footnotes"
  );
  assert.equal(replaceBlockedReason(withPart("word/endnotes.xml", '<w:endnotes xmlns:w="x"><w:endnote w:id="-1"/></w:endnotes>')), "");
  assert.equal(replaceBlockedReason(withPart("word/footnotes.xml", '<w:footnotes xmlns:w="x"><w:footnote w:id="-1"/><w:footnote w:id="0"/></w:footnotes>')), "");
  const revised = base.map((entry) =>
    entry.name === "word/document.xml"
      ? { name: entry.name, data: enc(new TextDecoder().decode(entry.data).replace("<w:t>", '<w:ins w:id="1"><w:r><w:t>')) }
      : entry
  );
  assert.equal(replaceBlockedReason(revised), "tracked changes");
  const controlled = base.map((entry) =>
    entry.name === "word/document.xml"
      ? { name: entry.name, data: enc(new TextDecoder().decode(entry.data).replace("<w:p>", "<w:sdt><w:sdtContent><w:p>")) }
      : entry
  );
  assert.equal(replaceBlockedReason(controlled), "content controls");
});

test("track changes and comments skip the whole-document replace", async () => {
  const commented = await writeZip((await readAllEntries(await webLetter())).concat([
    { name: "word/comments.xml", data: new TextEncoder().encode('<w:comments xmlns:w="x"><w:comment w:id="1"/></w:comments>') },
  ]));
  for (const [label, letter, tracking] of [["comments", commented, "Off"], ["tracking", await webLetter(), "TrackAll"]]) {
    let replaced = false;
    const Word = {
      InsertLocation: { replace: "Replace", start: "Start" },
      async run(cb) {
        return cb({
          document: {
            changeTrackingMode: tracking,
            load() {},
            insertFileFromBase64() { replaced = true; },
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
    const session = createSession({ Word, Office });
    assert.equal(await session.installFirstPageLetterhead(payload), false, label);
    assert.equal(replaced, false, label);
  }
});
