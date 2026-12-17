import assert from "node:assert/strict";
import { readFileSync } from "node:fs";
import { dirname, resolve } from "node:path";
import { fileURLToPath } from "node:url";
import test from "node:test";
import { insertLetterhead, removeLetterhead } from "../src/addin/apply.js";
import { createSession, EMPTY_HEADER_OOXML, HEADER_DISTANCE_POINTS, LETTERHEAD_TAG } from "../src/addin/word.js";
import { firstSectionHasTitlePg } from "../src/addin/zip-read.js";
import { buildContinuationPayload, buildInsertPayload, buildSampleLetter } from "../src/letterhead/package.mjs";

const root = resolve(dirname(fileURLToPath(import.meta.url)), "..");
const source = {
  headerXml: readFileSync(resolve(root, "src/letterhead/source/header2.xml"), "utf8"),
  headerRels: readFileSync(resolve(root, "src/letterhead/source/header2.xml.rels"), "utf8"),
  logo: readFileSync(resolve(root, "src/letterhead/source/logo.png")),
  continuationXml: readFileSync(resolve(root, "src/letterhead/source/header1.xml"), "utf8"),
};
const payload = buildInsertPayload(source);
const continuation = buildContinuationPayload(source.continuationXml);
const letterheadPayload = {
  ooxml: payload.ooxml,
  base64: payload.base64,
  header: { xml: source.headerXml, rels: source.headerRels },
  continuation,
};

function createHost(options = {}) {
  const state = {
    headers: {
      FirstPage: options.first || "",
      Primary: options.primary || "",
    },
    paragraphs: ["Dear Client,", "Please review the enclosed trust."],
    controls: [],
    calls: [],
    bodyReads: 0,
    fileReads: 0,
  };
  if (options.seedControl) {
    state.controls.push({
      tag: LETTERHEAD_TAG,
      title: "Kapadia Law letterhead",
      appearance: "Hidden",
      deleted: false,
      delete(keepContent) {
        state.calls.push(["cc-delete", keepContent]);
        this.deleted = true;
      },
    });
  }
  function liveControls(tag) {
    return state.controls.filter((item) => item.tag === tag && !item.deleted);
  }
  function insertedRange() {
    return {
      insertContentControl() {
        const control = {
          tag: "",
          title: "",
          appearance: "",
          deleted: false,
          delete(keepContent) {
            state.calls.push(["cc-delete", keepContent]);
            this.deleted = true;
          },
        };
        state.controls.push(control);
        return control;
      },
    };
  }
  const Word = {
    HeaderFooterType: { firstPage: "FirstPage", primary: "Primary" },
    InsertLocation: { replace: "Replace", start: "Start" },
    ContentControlAppearance: { hidden: "Hidden" },
    async run(callback) {
      const context = {
        document: {
          contentControls: {
            getByTag(tag) {
              return {
                load() {
                  state.calls.push(["cc-load", tag]);
                },
                get items() {
                  return liveControls(tag);
                },
              };
            },
          },
          get body() {
            state.bodyReads += 1;
            if (!options.allowBody) throw new Error("body was accessed");
            return {
              insertOoxml(ooxml, loc) {
                state.calls.push(["body-ooxml", loc]);
                if (loc === "Replace") throw new Error("body replace is not allowed");
                if (options.failOoxml) throw new Error("ooxml failed");
                if (!String(ooxml).includes("29 Walter Hammond Place")) {
                  throw new Error("ooxml is missing the letterhead");
                }
                if (String(ooxml).includes("<w:titlePg")) throw new Error("payload must not set titlePg");
                return insertedRange();
              },
              insertFileFromBase64(b64, loc) {
                state.calls.push(["body-base64", loc]);
                if (loc === "Replace") throw new Error("body replace is not allowed");
                if (typeof b64 !== "string" || b64.length < 1000) throw new Error("docx package missing");
                if (b64 === letterheadPayload.base64) throw new Error("body package was not repositioned");
                return insertedRange();
              },
            };
          },
          sections: {
            getFirst() {
              return {
                pageSetup: {
                  load(prop) {
                    state.calls.push(["setup-load", prop]);
                    if (options.failSetupLoad) throw new Error("page setup cannot be read");
                  },
                  get headerDistance() {
                    return state.distance;
                  },
                  get leftMargin() {
                    return options.leftMarginPoints ?? 72;
                  },
                  get rightMargin() {
                    return options.rightMarginPoints ?? options.leftMarginPoints ?? 72;
                  },
                  get pageWidth() {
                    return options.pageWidthPoints ?? 612;
                  },
                  set differentFirstPageHeaderFooter(value) {
                    state.calls.push(["flag", value]);
                    if (options.failFlag) throw new Error("page setup unsupported");
                  },
                  set headerDistance(value) {
                    state.calls.push(["distance", value]);
                    if (options.failDistance) throw new Error("distance unsupported");
                    state.distance = options.dropDistance ? 36 : value;
                  },
                },
                getHeader(type) {
                  return {
                    paragraphs: {
                      getLast() {
                        const last = {
                          text: "",
                          font: {},
                          load() {},
                          set style(name) {
                            state.calls.push(["tail-style", type, name]);
                          },
                        };
                        state.tail = last;
                        return last;
                      },
                    },
                    getRange() {
                      return {
                        get text() {
                          return state.headers[type];
                        },
                        load(prop) {
                          state.calls.push(["load", type, prop]);
                        },
                        insertOoxml(ooxml, loc) {
                          state.calls.push(["ooxml", type, loc]);
                          state.lastOoxml = String(ooxml);
                          state.ooxmlByType = state.ooxmlByType || {};
                          state.ooxmlByType[type] = String(ooxml);
                          if (options.failOoxml) throw new Error("ooxml failed");
                          const text = String(ooxml);
                          if (text.includes('w:val="none"') && !text.includes("29 Walter Hammond Place") && !text.includes("LAW OFFICES OF TEJAS S. KAPADIA PC")) {
                            state.headers[type] = "";
                            return;
                          }
                          const continuationHeader = text.includes("LAW OFFICES OF TEJAS S. KAPADIA PC") && text.includes("Page") && !text.includes("29 Walter Hammond Place");
                          if (!continuationHeader && !text.includes("29 Walter Hammond Place")) {
                            throw new Error("ooxml is missing the letterhead");
                          }
                          state.headers[type] = continuationHeader ? "LAW OFFICES OF TEJAS S. KAPADIA PC Page 2" : "29 Walter Hammond Place KAPADIA";
                        },
                        insertFileFromBase64(b64, loc) {
                          state.calls.push(["base64", type, loc]);
                          if (typeof b64 !== "string" || b64.length < 100) throw new Error("unexpected package");
                          if (type === "FirstPage" && b64 !== letterheadPayload.base64) throw new Error("unexpected package");
                          state.headers[type] = type === "Primary" ? "LAW OFFICES OF TEJAS S. KAPADIA PC Page 2" : "29 Walter Hammond Place KAPADIA";
                        },
                      };
                    },
                    clear() {
                      state.calls.push(["clear", type]);
                      state.headers[type] = "";
                    },
                  };
                },
              };
            },
          },
        },
        async sync() {
          state.calls.push(["sync"]);
        },
      };
      return callback(context);
    },
  };

  const bytes = options.fileBytes || new Uint8Array();
  const Office = {
    AsyncResultStatus: { Succeeded: "succeeded", Failed: "failed" },
    FileType: { Compressed: "compressed" },
    context: {
      document: {
        getFileAsync(type, opts, callback) {
          state.fileReads += 1;
          if (options.failFile) {
            callback({ status: "failed", error: new Error("file unavailable") });
            return;
          }
          const data = Array.from(bytes);
          const sliceSize = 80;
          const slices = [];
          for (let i = 0; i < data.length; i += sliceSize) slices.push(data.slice(i, i + sliceSize));
          if (slices.length === 0) slices.push([]);
          const file = {
            sliceCount: slices.length,
            getSliceAsync(index, done) {
              done({ status: "succeeded", value: { data: slices[index] } });
            },
            closeAsync(done) {
              state.calls.push(["file-closed"]);
              if (done) done();
            },
          };
          callback({ status: "succeeded", value: file });
        },
      },
    },
  };
  return { Word, Office, state };
}

test("the letter is not uploaded, and only a safe web header install replaces the document", () => {
  const src = readFileSync(resolve(root, "src/addin/word.js"), "utf8");
  assert.equal(src.includes("getOoxml"), false);
  assert.equal(src.includes("body.insertOoxml(payload.ooxml, Word.InsertLocation.replace)"), false);
  assert.equal(src.includes("body.insertFileFromBase64(payload.base64, Word.InsertLocation.replace)"), false);
  assert.equal(src.includes("body.insertOoxml(payload.ooxml, Word.InsertLocation.start)"), true);
  assert.equal(src.includes("document.insertFileFromBase64"), true);
  assert.equal(src.includes("importStyles: true"), true);
  assert.equal(src.includes("importParagraphSpacing: true"), true);
  assert.equal(src.includes("fetch("), false);
  assert.equal(src.includes("XMLHttpRequest"), false);
});

test("insert turns on different first page, sets header distance, and replaces the first-page header", async () => {
  const host = createHost({ primary: "29 Walter Hammond Place KAPADIA" });
  const session = createSession(host);
  const result = await insertLetterhead(session, letterheadPayload);
  assert.equal(result.placement, "first-page");
  assert.equal(host.state.bodyReads, 0);
  assert.equal(host.state.fileReads, 0);
  assert.equal(host.state.headers.Primary, "LAW OFFICES OF TEJAS S. KAPADIA PC Page 2");
  assert.ok(host.state.calls.some((call) => call[0] === "ooxml" && call[1] === "Primary"));
  const flat = host.state.calls.flat();
  assert.ok(flat.indexOf("flag") < flat.indexOf("ooxml"));
  assert.ok(host.state.calls.some((call) => call[0] === "flag" && call[1] === true));
  assert.ok(host.state.calls.some((call) => call[0] === "distance" && call[1] === HEADER_DISTANCE_POINTS));
  assert.ok(host.state.calls.some((call) => call[0] === "ooxml" && call[1] === "FirstPage" && call[2] === "Replace"));
  assert.equal(HEADER_DISTANCE_POINTS, 25.9);
});

test("header distance can fail without giving up on different first page", async () => {
  const host = createHost({ failDistance: true });
  const session = createSession(host);
  const result = await insertLetterhead(session, letterheadPayload);
  assert.equal(result.differentFirstPage, true);
  assert.equal(host.state.headers.FirstPage.includes("KAPADIA"), true);
});

test("falls back to the docx package when flat OPC is rejected", async () => {
  const host = createHost({ failOoxml: true });
  const session = createSession(host);
  await insertLetterhead(session, letterheadPayload);
  assert.ok(host.state.calls.some((call) => call[0] === "base64" && call[1] === "FirstPage" && call[2] === "Replace"));
  assert.equal(host.state.bodyReads, 0);
});

test("without page setup, reads the package and still does not write later pages or the body", async () => {
  const sample = buildSampleLetter(source);
  const host = createHost({ failFlag: true, fileBytes: sample, primary: "Keep this running header" });
  const session = createSession(host);
  const result = await insertLetterhead(session, letterheadPayload);
  assert.equal(result.placement, "first-page");
  assert.equal(result.differentFirstPage, true);
  assert.equal(host.state.headers.Primary, "Keep this running header");
  assert.equal(host.state.fileReads, 1);
  assert.ok(host.state.calls.some((call) => call[0] === "file-closed"));
  assert.equal(host.state.bodyReads, 0);
});

test("a document that already has Different First Page uses the header and drops a body copy", async () => {
  const sample = buildSampleLetter(source);
  const host = createHost({
    failFlag: true,
    fileBytes: sample,
    seedControl: true,
    primary: "Keep this running header",
  });
  const session = createSession(host);
  const result = await insertLetterhead(session, letterheadPayload);
  assert.equal(result.placement, "first-page");
  assert.equal(host.state.bodyReads, 0);
  assert.equal(host.state.headers.Primary, "Keep this running header");
  assert.equal(host.state.controls.some((item) => item.tag === LETTERHEAD_TAG && !item.deleted), false);
  assert.deepEqual(host.state.paragraphs, ["Dear Client,", "Please review the enclosed trust."]);
});

test("Word on the web puts one letterhead at the start and leaves the letter text", async () => {
  const plain = buildInsertPayload(source).docx;
  assert.equal(await firstSectionHasTitlePg(plain), false);
  assert.equal(letterheadPayload.ooxml.includes("<w:titlePg"), false);
  const host = createHost({
    failFlag: true,
    allowBody: true,
    fileBytes: plain,
    first: "29 Walter Hammond Place KAPADIA",
    primary: "LAW OFFICES OF TEJAS S. KAPADIA PC Page 2",
  });
  const session = createSession(host);
  const result = await insertLetterhead(session, letterheadPayload);
  assert.deepEqual(result, { placement: "body-first-page", differentFirstPage: false });
  assert.equal(host.state.headers.FirstPage, "");
  assert.equal(host.state.headers.Primary, "LAW OFFICES OF TEJAS S. KAPADIA PC Page 2");
  assert.deepEqual(host.state.paragraphs, ["Dear Client,", "Please review the enclosed trust."]);
  const live = host.state.controls.filter((item) => item.tag === LETTERHEAD_TAG && !item.deleted);
  assert.equal(live.length, 1);
  assert.equal(live[0].appearance, "Hidden");
  assert.ok(host.state.calls.some((call) => call[0] === "body-ooxml" && call[1] === "Start"));

  await insertLetterhead(session, letterheadPayload);
  const again = host.state.controls.filter((item) => item.tag === LETTERHEAD_TAG && !item.deleted);
  assert.equal(again.length, 1);
  assert.deepEqual(host.state.paragraphs, ["Dear Client,", "Please review the enclosed trust."]);
});

test("Word on the web uses the docx package when flat OPC is rejected", async () => {
  const plain = buildInsertPayload(source).docx;
  const host = createHost({ failFlag: true, allowBody: true, failOoxml: true, fileBytes: plain });
  const session = createSession(host);
  await insertLetterhead(session, letterheadPayload);
  assert.ok(host.state.calls.some((call) => call[0] === "body-ooxml" && call[1] === "Start"));
  assert.ok(host.state.calls.some((call) => call[0] === "body-base64" && call[1] === "Start"));
  assert.equal(host.state.controls.filter((item) => !item.deleted && item.tag === LETTERHEAD_TAG).length, 1);
  assert.deepEqual(host.state.paragraphs, ["Dear Client,", "Please review the enclosed trust."]);
});

test("remove clears the letterhead header and leaves other headers and the letter text", async () => {
  const host = createHost({
    first: "29 Walter Hammond Place KAPADIA",
    primary: "LAW OFFICES OF TEJAS S. KAPADIA PC Page 2",
    seedControl: true,
  });
  const session = createSession(host);
  const result = await removeLetterhead(session);
  assert.equal(result.removed, true);
  assert.equal(host.state.headers.FirstPage, "");
  assert.equal(host.state.headers.Primary, "");
  assert.equal(host.state.bodyReads, 0);
  assert.equal(host.state.controls.some((item) => !item.deleted), false);
  assert.deepEqual(host.state.paragraphs, ["Dear Client,", "Please review the enclosed trust."]);
  assert.equal(host.state.ooxmlByType.FirstPage, EMPTY_HEADER_OOXML);
  assert.equal(host.state.ooxmlByType.Primary, EMPTY_HEADER_OOXML);
  assert.ok(EMPTY_HEADER_OOXML.includes('<w:bottom w:val="none"/>'));
  assert.equal(EMPTY_HEADER_OOXML.includes('w:color="1F2A44"'), false);
  assert.equal(EMPTY_HEADER_OOXML.includes('w:sz="6"'), false);
  assert.equal(host.state.calls.some((call) => call[0] === "clear"), false);
});

test("remove still clears both headers when Word rejects the empty paragraph", async () => {
  const host = createHost({
    first: "29 Walter Hammond Place KAPADIA",
    primary: "LAW OFFICES OF TEJAS S. KAPADIA PC\tPage ",
    failOoxml: true,
  });
  const session = createSession(host);
  const result = await removeLetterhead(session);
  assert.equal(result.removed, true);
  assert.equal(host.state.headers.FirstPage, "");
  assert.equal(host.state.headers.Primary, "");
  assert.ok(host.state.calls.some((call) => call[0] === "clear" && call[1] === "FirstPage"));
  assert.ok(host.state.calls.some((call) => call[0] === "clear" && call[1] === "Primary"));
});

test("header range insert carries its own style, the margin indent, and a sentinel last paragraph", async () => {
  const host = createHost({ leftMarginPoints: 72 });
  const session = createSession(host);
  const result = await insertLetterhead(session, letterheadPayload);
  assert.equal(result.placement, "first-page");
  assert.equal(host.state.fileReads, 0);
  const ooxml = host.state.ooxmlByType.FirstPage;
  assert.ok(ooxml.includes('w:styleId="KapadiaLetterhead"'));
  assert.equal(ooxml.includes("tblpPr"), false);
  assert.ok(ooxml.includes('<w:tblInd w:w="-173" w:type="dxa"/>'));
  assert.ok(ooxml.includes('<w:tab w:pos="9173" w:val="right"/>'));
  assert.equal(ooxml.includes('w:pos="9346"'), false);
  assert.ok(/<w:p><w:pPr><w:pStyle w:val="KapadiaLetterhead"\/><w:spacing w:before="0" w:after="0" w:line="20" w:lineRule="exact"\/>[\s\S]*?<\/w:p><w:sectPr/.test(ooxml));
  assert.ok(host.state.calls.some((call) => call[0] === "tail-style" && call[2] === "Kapadia Letterhead"));
  assert.equal(host.state.tail.spaceAfter, 0);
  assert.equal(host.state.tail.font.size, 1);
  const primary = host.state.ooxmlByType.Primary;
  assert.ok(primary.includes('w:pos="9000"'));
  assert.ok(primary.includes('w:val="clear" w:pos="4680"'));
  assert.ok(primary.includes("KapadiaContinuation"));
  assert.ok(primary.includes("PAGE"));
  assert.equal(primary.includes("29 Walter Hammond Place"), false);
  assert.equal(primary.includes('w:val="center"'), false);
});

test("when Word keeps a different header distance, the safe document replace is tried first", async () => {
  const sample = buildSampleLetter(source);
  const host = createHost({ dropDistance: true, fileBytes: sample });
  const session = createSession(host);
  let tried = 0;
  session.installFirstPageLetterhead = async () => {
    tried += 1;
    return true;
  };
  const result = await insertLetterhead(session, letterheadPayload);
  assert.equal(tried, 1);
  assert.equal(result.method, "document-replace");
  assert.equal(host.state.calls.some((call) => call[0] === "ooxml"), false);
});

test("when the header distance cannot be read and replace is refused, the header range is still used", async () => {
  const host = createHost({ failSetupLoad: true });
  const session = createSession(host);
  session.installFirstPageLetterhead = async () => false;
  const result = await insertLetterhead(session, letterheadPayload);
  assert.equal(result.placement, "first-page");
  assert.ok(host.state.calls.some((call) => call[0] === "ooxml" && call[1] === "FirstPage"));
});
