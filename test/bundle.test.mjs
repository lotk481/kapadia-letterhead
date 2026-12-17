import assert from "node:assert/strict";
import { execFileSync } from "node:child_process";
import { readFileSync } from "node:fs";
import { dirname, resolve } from "node:path";
import { fileURLToPath } from "node:url";
import test from "node:test";
import { messages } from "../src/addin/messages.js";

const root = resolve(dirname(fileURLToPath(import.meta.url)), "..");

test("dialog text matches the shared messages", () => {
  const html = readFileSync(resolve(root, "public/message.html"), "utf8");
  for (const value of Object.values(messages)) {
    assert.equal(html.includes(value), true, value);
  }
});

test("built add-in files point at one origin and include the letterhead", () => {
  const manifest = readFileSync(resolve(root, "public/manifest.xml"), "utf8");
  const bundle = readFileSync(resolve(root, "public/kapadia.js"), "utf8");
  const rootManifest = readFileSync(resolve(root, "manifest.xml"), "utf8");
  const distManifest = readFileSync(resolve(root, "dist/manifest.xml"), "utf8");
  assert.equal(manifest.includes("__ORIGIN__"), false);
  assert.equal(manifest.includes("localhost"), false);
  assert.equal(manifest.includes("https://lotk481.github.io/kapadia-letterhead/"), true);
  assert.equal(manifest.includes("<Version>1.1.1.0</Version>"), true);
  assert.equal(rootManifest, manifest);
  assert.equal(distManifest, manifest);
  assert.equal(manifest.includes("Insert Letterhead"), true);
  assert.equal(manifest.includes("removeLetterhead"), true);
  assert.equal(manifest.includes("Kapadia Law"), true);
  assert.equal(bundle.includes("29 Walter Hammond Place"), true);
  assert.equal(bundle.includes("LAW OFFICES OF TEJAS S. KAPADIA PC"), true);
  assert.equal(bundle.includes("KapadiaContinuation"), true);
  for (const page of ["public/commands.html", "public/taskpane.html", "dist/commands.html", "dist/taskpane.html"]) {
    assert.equal(readFileSync(resolve(root, page), "utf8").includes("kapadia.js?v=1.1.6"), true, page);
  }
  assert.equal(bundle.includes("runInsert"), true);
  assert.equal(bundle.includes("KapadiaLaw.Letterhead"), true);
  assert.equal(bundle.includes("needs-title-page"), false);
  assert.equal(bundle.includes("[CLIENT NAMES]"), false);
  const headers = JSON.parse(readFileSync(resolve(root, "public/staticwebapp.config.json"), "utf8"));
  const csp = headers.globalHeaders["Content-Security-Policy"];
  assert.equal(csp.includes("frame-ancestors"), true);
  assert.equal(csp.includes("https://*.officeapps.live.com"), true);
  assert.equal(csp.includes("https://*.office.com"), true);
  assert.equal(JSON.stringify(headers).includes("X-Frame-Options"), false);
  assert.equal(bundle.includes("fill_letter"), false);
  execFileSync("python3", [
    "-c",
    "import sys, xml.etree.ElementTree as ET; ET.parse(sys.argv[1])",
    resolve(root, "public/manifest.xml"),
  ]);
  const ids = [...manifest.matchAll(/resid="([^"]+)"/g)].map((match) => match[1]);
  for (const id of ids) {
    assert.equal(manifest.includes(`id="${id}"`), true, id);
  }
});
