import assert from "node:assert/strict";
import { execFileSync } from "node:child_process";
import { createHash } from "node:crypto";
import { mkdtempSync, readFileSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { dirname, resolve } from "node:path";
import { fileURLToPath } from "node:url";
import test from "node:test";
import {
  buildContinuationPayload,
  buildInsertPayload,
  buildSampleLetter,
  extractHeaderInner,
  textNodes,
  unzipSync,
} from "../src/letterhead/package.mjs";

const root = resolve(dirname(fileURLToPath(import.meta.url)), "..");
const source = {
  headerXml: readFileSync(resolve(root, "src/letterhead/source/header2.xml"), "utf8"),
  headerRels: readFileSync(resolve(root, "src/letterhead/source/header2.xml.rels"), "utf8"),
  logo: readFileSync(resolve(root, "src/letterhead/source/logo.png")),
  continuationXml: readFileSync(resolve(root, "src/letterhead/source/header1.xml"), "utf8"),
};

const EXPECTED_TEXT = [
  "LAW OFFICES OF",
  "TEJAS S. KAPADIA PC",
  "29 Walter Hammond Place, Waldwick, NJ 07463",
  "T  ",
  "(201) 632-1529",
  "F  ",
  "(201) 447-2922",
  "tejas@kapadialaw.com",
  "michelle@kapadialaw.com",
  "Tejas S. Kapadia",
  "*",
  "*",
  "Licensed in NJ, NY & NJ Federal Bar",
  "Michelle A. Ali",
  "*",
  "Enrolled Agent with the IRS",
];

const LEAKS = ["[CLIENT NAMES]", "[TRUST NAME]", "fill_letter", "OPT:KEY", "F:KEY", "Revocable Trust Analysis"];

function sha(buf) {
  return createHash("sha256").update(buf).digest("hex");
}

function assertXml(xml) {
  execFileSync("python3", ["-c", "import sys, xml.etree.ElementTree as ET; ET.fromstring(sys.stdin.read())"], {
    input: xml,
  });
}

test("header text, logo, colors, and symbol match the December template", () => {
  assert.deepEqual(textNodes(source.headerXml), EXPECTED_TEXT);
  assert.equal((source.headerXml.match(/w:char="F074"/g) || []).length, 2);
  assert.equal((source.headerXml.match(/w:font="Wingdings"/g) || []).length, 2);
  assert.ok(source.headerXml.includes('w:color w:val="1F2A44"'));
  assert.ok(source.headerXml.includes('w:color w:val="404040"'));
  assert.ok(source.headerXml.includes('w:sz w:val="38"'));
  assert.ok(source.headerXml.includes('w:sz w:val="17"'));
  assert.ok(source.headerXml.includes('w:val="single" w:sz="6" w:space="5" w:color="1F2A44"'));
  assert.ok(source.headerXml.includes('<w:gridCol w:w="1269"/>'));
  assert.ok(source.headerXml.includes('<w:gridCol w:w="4629"/>'));
  assert.ok(source.headerXml.includes('<w:gridCol w:w="3807"/>'));
  assert.ok(source.headerXml.includes('cx="577596" cy="548640"'));
  assert.ok(source.headerXml.includes("mailto:tejas@kapadialaw.com") === false);
  assert.ok(source.headerRels.includes("mailto:tejas@kapadialaw.com"));
  assert.ok(source.headerRels.includes("mailto:michelle@kapadialaw.com"));
  for (const leak of LEAKS) assert.equal(source.headerXml.includes(leak), false);
});

test("insert payload carries the header markup and the original logo bytes", () => {
  const payload = buildInsertPayload(source);
  const parts = unzipSync(payload.docx);
  const documentXml = parts.get("word/document.xml").toString("utf8");
  assert.ok(documentXml.includes(extractHeaderInner(source.headerXml)));
  assert.deepEqual(textNodes(documentXml), EXPECTED_TEXT);
  assert.equal(sha(parts.get("word/media/kapadia_lh_logo1.png")), sha(source.logo));
  assert.ok(parts.get("word/_rels/document.xml.rels").toString("utf8").includes('Id="rId1"'));
  assert.equal(documentXml.includes("<w:titlePg"), false);
  for (const leak of LEAKS) {
    assert.equal(documentXml.includes(leak), false);
    assert.equal(payload.ooxml.includes(leak), false);
  }
  assertXml(payload.ooxml);
  const b64 = payload.ooxml.match(/<pkg:binaryData>([\s\S]*?)<\/pkg:binaryData>/)[1].replace(/\s/g, "");
  assert.equal(sha(Buffer.from(b64, "base64")), sha(source.logo));
  assert.equal(payload.base64.length > 1000, true);
  const dir = mkdtempSync(tmpdir() + "/kapadia-");
  const docxPath = dir + "/payload.docx";
  writeFileSync(docxPath, payload.docx);
  execFileSync("python3", [
    "-c",
    "import sys, zipfile; z=zipfile.ZipFile(sys.argv[1]); assert 'word/document.xml' in z.namelist(); assert z.testzip() is None; z.read('word/media/kapadia_lh_logo1.png')",
    docxPath,
  ]);
});

test("sample letter keeps body text and puts the exact header on page 1 only", () => {
  const page1 = ["Smith & Jones <keep this>"];
  const page2 = ["Page two stays plain."];
  const docx = buildSampleLetter(source, { page1, page2 });
  const parts = unzipSync(docx);
  assert.equal(parts.get("word/header2.xml").toString("utf8"), source.headerXml);
  assert.equal(parts.get("word/_rels/header2.xml.rels").toString("utf8"), source.headerRels);
  assert.equal(sha(parts.get("word/media/kapadia_lh_logo1.png")), sha(source.logo));
  const header1 = parts.get("word/header1.xml").toString("utf8");
  assert.equal(header1, source.continuationXml);
  assert.equal(header1.includes("Waldwick"), false);
  assert.ok(header1.includes("LAW OFFICES OF TEJAS S. KAPADIA PC"));
  assert.ok(header1.includes("> PAGE <"));
  assert.ok(header1.includes('w:pos="9346"'));
  const documentXml = parts.get("word/document.xml").toString("utf8");
  assert.deepEqual(textNodes(documentXml), page1.concat(page2));
  assert.equal(documentXml.includes("Waldwick"), false);
  assert.ok(documentXml.includes("<w:titlePg/>"));
  assert.ok(documentXml.includes('w:header="518"'));
  assert.equal(documentXml.includes("footerReference"), false);
  assert.ok(documentXml.includes("&amp;"));
  assert.ok(documentXml.includes("&lt;keep this&gt;"));
});
