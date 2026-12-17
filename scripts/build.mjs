import { cpSync, mkdirSync, readFileSync, rmSync, writeFileSync, copyFileSync } from "node:fs";
import { dirname, resolve } from "node:path";
import { fileURLToPath } from "node:url";
import esbuild from "esbuild";
import { buildContinuationPayload, buildInsertPayload } from "../src/letterhead/package.mjs";

const root = resolve(dirname(fileURLToPath(import.meta.url)), "..");
const originFlag = process.argv.find((arg) => arg.startsWith("--origin="));
const origin = (originFlag ? originFlag.slice("--origin=".length) : process.env.ADDIN_ORIGIN || "https://lotk481.github.io/kapadia-letterhead").replace(/\/$/, "");

const source = {
  headerXml: readFileSync(resolve(root, "src/letterhead/source/header2.xml"), "utf8"),
  headerRels: readFileSync(resolve(root, "src/letterhead/source/header2.xml.rels"), "utf8"),
  logo: readFileSync(resolve(root, "src/letterhead/source/logo.png")),
  continuationXml: readFileSync(resolve(root, "src/letterhead/source/header1.xml"), "utf8"),
};

const payload = buildInsertPayload(source);
const continuation = buildContinuationPayload(source.continuationXml);
const generatedDir = resolve(root, "src/generated");
mkdirSync(generatedDir, { recursive: true });
writeFileSync(
  resolve(generatedDir, "payload.js"),
  "export const payload = " +
    JSON.stringify({
      ooxml: payload.ooxml,
      base64: payload.base64,
      header: { xml: source.headerXml, rels: source.headerRels },
      continuation: { xml: continuation.xml, ooxml: continuation.ooxml, base64: continuation.base64 },
    }) +
    ";\n"
);

const publicDir = resolve(root, "public");
mkdirSync(resolve(publicDir, "assets"), { recursive: true });
copyFileSync(resolve(root, "src/letterhead/source/logo.png"), resolve(publicDir, "assets/logo.png"));

const manifest = readFileSync(resolve(root, "src/manifest.template.xml"), "utf8").replaceAll("__ORIGIN__", origin);
writeFileSync(resolve(publicDir, "manifest.xml"), manifest);
writeFileSync(resolve(root, "manifest.xml"), manifest);

await esbuild.build({
  absWorkingDir: root,
  entryPoints: ["src/addin/entry.js"],
  bundle: true,
  format: "iife",
  globalName: "KapadiaLetterhead",
  outfile: "public/kapadia.js",
  platform: "browser",
  target: ["es2018"],
  legalComments: "none",
});

const distDir = resolve(root, "dist");
rmSync(distDir, { recursive: true, force: true });
cpSync(publicDir, distDir, { recursive: true });
writeFileSync(resolve(distDir, ".nojekyll"), "");

console.log("Built Kapadia Law letterhead for " + origin);
