import assert from "node:assert/strict";
import { execFileSync } from "node:child_process";
import { existsSync, mkdtempSync, readFileSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { dirname, resolve } from "node:path";
import { fileURLToPath } from "node:url";
import test from "node:test";
import { buildInsertPayload, textNodes } from "../src/letterhead/package.mjs";
import { readZipDocumentXml, replaceZipEntry } from "../src/addin/zip-read.js";
import { base64ForWeb, documentXmlForWeb, ooxmlForWeb } from "../src/letterhead/web-layout.mjs";

const root = resolve(dirname(fileURLToPath(import.meta.url)), "..");
const source = {
  headerXml: readFileSync(resolve(root, "src/letterhead/source/header2.xml"), "utf8"),
  headerRels: readFileSync(resolve(root, "src/letterhead/source/header2.xml.rels"), "utf8"),
  logo: readFileSync(resolve(root, "src/letterhead/source/logo.png")),
};

function has(cmd) {
  return (process.env.PATH || "").split(":").some((dir) => dir && existsSync(`${dir}/${cmd}`));
}

test("web layout anchors the letterhead to the page and leaves the header package alone", async () => {
  const payload = buildInsertPayload(source);
  assert.equal(payload.ooxml.includes("w:tblpPr"), false);
  const web = ooxmlForWeb(payload.ooxml);
  assert.equal(web.includes('w:tblpX="1267"'), true);
  assert.equal(web.includes('w:tblpY="518"'), true);
  assert.equal(web.includes('w:horzAnchor="page"'), true);
  assert.equal(web.includes('w:vertAnchor="page"'), true);
  assert.equal(web.includes("<w:titlePg"), false);
  assert.equal(web.includes('w:gridSpan w:val="3"'), true);
  assert.deepEqual(textNodes(web), textNodes(payload.ooxml));
  const desktop = payload.ooxml.match(/<pkg:part pkg:name="\/word\/document.xml"[\s\S]*?<pkg:xmlData>([\s\S]*?)<\/pkg:xmlData>/)[1];
  const laid = documentXmlForWeb(desktop);
  assert.ok(desktop.indexOf("</w:tbl>") < desktop.indexOf("<w:pBdr>"));
  assert.ok(laid.indexOf("<w:pBdr>") < laid.lastIndexOf("</w:tbl>"));
  const docx = Buffer.from(await base64ForWeb(payload.base64), "base64");
  const stored = await readZipDocumentXml(docx);
  assert.equal(stored.includes('w:tblpY="518"'), true);
  assert.equal(stored.includes("29 Walter Hammond Place"), true);
});

function withLetter(xml, { top, left, right, page2 }) {
  const date = '<w:p><w:r><w:t>December 16, 2026</w:t></w:r></w:p>';
  const next = page2
    ? '<w:p><w:r><w:br w:type="page"/></w:r></w:p><w:p><w:r><w:t>Page two stays plain.</w:t></w:r></w:p>'
    : "";
  return xml.replace(
    /<w:pgMar w:top="\d+" w:right="\d+" w:bottom="1008" w:left="\d+"/,
    `<w:pgMar w:top="${top}" w:right="${right}" w:bottom="1008" w:left="${left}"`
  ).replace("<w:sectPr>", `${date}${next}<w:sectPr>`);
}

function wordsOnPage(pdf, page) {
  const html = execFileSync("pdftotext", ["-bbox", "-f", String(page), "-l", String(page), pdf, "-"], {
    encoding: "utf8",
  });
  return [...html.matchAll(/<word xMin="([^"]+)" yMin="([^"]+)" xMax="([^"]+)" yMax="([^"]+)">([^<]*)<\/word>/g)].map(
    (match) => ({
      x: Number(match[1]) / 72,
      y: Number(match[2]) / 72,
      text: match[5],
    })
  );
}

function ruleInches(pdf) {
  const dir = mkdtempSync(tmpdir() + "/kapadia-png-");
  execFileSync("pdftoppm", ["-f", "1", "-l", "1", "-r", "144", "-png", pdf, resolve(dir, "page")]);
  const script = `
from PIL import Image
im = Image.open(${JSON.stringify(resolve(dir, "page-1.png"))}).convert("RGB")
w, h = im.size
px = im.load()
bands = []
for y in range(int(2.6 * 144)):
    run = best = 0
    for x in range(w):
        r, g, b = px[x, y]
        if r < 80 and g < 80 and b < 80:
            run += 1
            best = max(best, run)
        else:
            run = 0
    if best >= 400:
        yi = y / 144
        if not bands or yi - bands[-1][1] > 0.03:
            bands.append([yi, yi])
        else:
            bands[-1][1] = yi
print(bands[0][0] if bands else -1)
`;
  return Number(execFileSync("python3", ["-c", script], { encoding: "utf8" }).trim());
}

function line(words, text) {
  return words.find((word) => word.text.includes(text));
}

test("rendered web letterhead matches the template header position", async (t) => {
  if (!has("soffice") || !has("pdftotext") || !has("pdftoppm")) {
    t.skip("LibreOffice or poppler is not available");
    return;
  }
  const payload = buildInsertPayload(source);
  const docx = Buffer.from(await base64ForWeb(payload.base64), "base64");
  const laid = await readZipDocumentXml(docx);
  const cases = [
    { name: "template-margins", top: 1094, left: 1267, right: 1267, dateX: 0.881, page2: true },
    { name: "one-inch-margins", top: 1440, left: 1440, right: 1440, dateX: 1.0, page2: false },
  ];
  const dir = mkdtempSync(tmpdir() + "/kapadia-web-");
  for (const item of cases) {
    const xml = withLetter(laid, item);
    const bytes = Buffer.from(await replaceZipEntry(docx, "word/document.xml", xml));
    const path = resolve(dir, item.name + ".docx");
    writeFileSync(path, bytes);
    execFileSync("soffice", ["--headless", "--norestore", "--convert-to", "pdf", "--outdir", dir, path], {
      stdio: "ignore",
    });
    const pdf = resolve(dir, item.name + ".pdf");
    const words = wordsOnPage(pdf, 1);
    const address = line(words, "Waldwick");
    const tejas = line(words, "Tejas");
    const date = line(words, "December");
    assert.ok(address && tejas && date, item.name);
    assert.ok(Math.abs(address.y - 0.36) < 0.04, item.name + " address " + address.y);
    assert.ok(Math.abs(tejas.y - 1.287) < 0.04, item.name + " attorney " + tejas.y);
    assert.ok(Math.abs(tejas.x - 0.881) < 0.04, item.name + " attorney x " + tejas.x);
    assert.ok(Math.abs(date.y - 1.898) < 0.04, item.name + " date " + date.y);
    assert.ok(Math.abs(date.x - item.dateX) < 0.04, item.name + " date x " + date.x);
    const rule = ruleInches(pdf);
    assert.ok(Math.abs(rule - 1.208) < 0.04, item.name + " rule " + rule);
    if (item.page2) {
      const page2 = wordsOnPage(pdf, 2);
      assert.equal(page2.some((word) => word.text.includes("Waldwick")), false);
      assert.ok(Math.abs(page2[0].y - 0.76) < 0.05, "page 2 " + page2[0].y);
    }
  }
});
