import { firstSectionHasTitlePg } from "./zip-read.js";
import { isEmptyHeader, isLetterhead } from "./detect.js";
import { layoutBodyForWeb } from "../letterhead/web-layout.mjs";
import { continuationHeaderXml, continuationInsertBytes, firstSectionPageBox } from "../letterhead/continuation.mjs";
import { addFirstPageLetterhead, firstSectionLeftMargin, replaceBlockedReason } from "../letterhead/first-page-header.mjs";
import { CONTINUATION_STYLE_NAME, LETTERHEAD_STYLE_NAME, ooxmlForContinuationRange, ooxmlForHeaderRange } from "../letterhead/header-range.mjs";
import { readAllEntries } from "./zip-read.js";

/** 518 twips, the template's distance from the page edge to the header. */
export const HEADER_DISTANCE_POINTS = 25.9;

/** Marks the letterhead block inserted at the top of the letter on Word for the web. */
export const LETTERHEAD_TAG = "KapadiaLaw.Letterhead";

/**
 * Replaces a header outright. header.clear() on Word on the web deletes the
 * runs and leaves the paragraph border, so the continuation rule stays visible.
 */
export const EMPTY_HEADER_OOXML =
  '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
  '<pkg:package xmlns:pkg="http://schemas.microsoft.com/office/2006/xmlPackage">' +
  '<pkg:part pkg:name="/_rels/.rels" pkg:contentType="application/vnd.openxmlformats-package.relationships+xml" pkg:padding="512"><pkg:xmlData>' +
  '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
  '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>' +
  "</Relationships></pkg:xmlData></pkg:part>" +
  '<pkg:part pkg:name="/word/document.xml" pkg:contentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"><pkg:xmlData>' +
  '<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body>' +
  '<w:p><w:pPr><w:pBdr><w:bottom w:val="none"/></w:pBdr><w:spacing w:before="0" w:after="0" w:line="240" w:lineRule="auto"/></w:pPr></w:p>' +
  "</w:body></w:document></pkg:xmlData></pkg:part>" +
  '<pkg:part pkg:name="/[Content_Types].xml" pkg:contentType="application/xml" pkg:padding="256"><pkg:xmlData>' +
  '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">' +
  '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>' +
  '<Default Extension="xml" ContentType="application/xml"/>' +
  '<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>' +
  "</Types></pkg:xmlData></pkg:part></pkg:package>";

const MAX_PEEK_BYTES = 20 * 1024 * 1024;

/** Document.insertFileFromBase64 accepts at most 4 MB. */
const MAX_REPLACE_BYTES = 4 * 1024 * 1024 - 64 * 1024;

function bytesToBase64(bytes) {
  let bin = "";
  const step = 32768;
  for (let i = 0; i < bytes.length; i += step) bin += String.fromCharCode(...bytes.subarray(i, i + step));
  return btoa(bin);
}

function base64ToBytes(value) {
  const bin = atob(value);
  const out = new Uint8Array(bin.length);
  for (let i = 0; i < bin.length; i++) out[i] = bin.charCodeAt(i) & 255;
  return out;
}

function fileInsertOptions(req) {
  // Without these, Word leaves styles and paragraph spacing behind (office-js #3357).
  const options = {
    importTheme: true,
    importStyles: true,
    importParagraphSpacing: true,
    importPageColor: true,
    importChangeTrackingMode: true,
  };
  if (req.isSetSupported("WordApi", "1.6")) {
    options.importCustomProperties = true;
    options.importCustomXmlParts = true;
  }
  if (req.isSetSupported("WordApi", "1.7")) options.importDifferentOddEvenPages = true;
  return options;
}

async function saveBeforeRead(Word) {
  try {
    await Word.run(async (context) => {
      if (typeof context.document.save !== "function") return;
      context.document.save();
      await context.sync();
    });
  } catch (error) {
    console.warn("Could not save before reading the letter.", error);
  }
}

async function trackChangesOn(Word) {
  try {
    return await Word.run(async (context) => {
      const doc = context.document;
      if (typeof doc.load !== "function") return false;
      doc.load("changeTrackingMode");
      await context.sync();
      return doc.changeTrackingMode === "TrackAll" || doc.changeTrackingMode === "TrackMineOnly";
    });
  } catch (error) {
    console.warn("Could not read track changes, so the document will not be replaced.", error);
    return true;
  }
}

async function logoFromPayload(payload) {
  const entries = await readAllEntries(base64ToBytes(payload.base64));
  const logo = entries.find((e) => e.name === "word/media/kapadia_lh_logo1.png");
  if (!logo) throw new Error("Letterhead logo is missing from the payload.");
  return logo.data;
}

function headerType(Word, kind) {
  const types = Word.HeaderFooterType;
  if (kind === "FirstPage") return types.firstPage;
  if (kind === "Primary") return types.primary;
  throw new Error("Unknown header " + kind);
}

function normalizeSlice(data) {
  if (data == null) return new Uint8Array();
  if (typeof data === "string") {
    const bin = atob(data);
    const out = new Uint8Array(bin.length);
    for (let i = 0; i < bin.length; i++) out[i] = bin.charCodeAt(i) & 255;
    return out;
  }
  if (data instanceof ArrayBuffer) return new Uint8Array(data);
  if (ArrayBuffer.isView(data)) return new Uint8Array(data.buffer, data.byteOffset, data.byteLength);
  if (Array.isArray(data)) return Uint8Array.from(data);
  return Uint8Array.from(data);
}

function readCompressedDocument(Office) {
  const Async = Office.AsyncResultStatus;
  return new Promise((resolve, reject) => {
    Office.context.document.getFileAsync(
      Office.FileType.Compressed,
      { sliceSize: 65536 },
      (result) => {
        if (result.status !== Async.Succeeded) {
          reject(result.error || new Error("Could not read the document package."));
          return;
        }
        const file = result.value;
        const slices = new Array(file.sliceCount);
        let index = 0;
        const finish = (error, bytes) => {
          file.closeAsync(() => {
            if (error) reject(error);
            else resolve(bytes);
          });
        };
        const next = () => {
          if (index >= file.sliceCount) {
            let length = 0;
            const parts = slices.map(normalizeSlice);
            for (const part of parts) length += part.length;
            const out = new Uint8Array(length);
            let offset = 0;
            for (const part of parts) {
              out.set(part, offset);
              offset += part.length;
            }
            finish(null, out);
            return;
          }
          file.getSliceAsync(index, (sliceResult) => {
            if (sliceResult.status !== Async.Succeeded) {
              finish(sliceResult.error || new Error("Could not read a document slice."));
              return;
            }
            slices[index] = sliceResult.value.data;
            index += 1;
            next();
          });
        };
        next();
      }
    );
  });
}

function tagControl(control, Word) {
  control.tag = LETTERHEAD_TAG;
  control.title = "Kapadia Law letterhead";
  const appearance = Word.ContentControlAppearance;
  control.appearance = appearance && appearance.hidden ? appearance.hidden : "Hidden";
}

/**
 * Inserts the letterhead package at the start of the letter and wraps that
 * inserted range in a content control. InsertLocation.start does not replace
 * the paragraphs already in the document.
 */
async function placeBodyLetterhead(Word, payload, method) {
  payload = await layoutBodyForWeb(payload);
  await Word.run(async (context) => {
    const existing = context.document.contentControls.getByTag(LETTERHEAD_TAG);
    existing.load("items");
    await context.sync();
    const previous = existing.items.slice();
    const body = context.document.body;
    const inserted =
      method === "ooxml"
        ? body.insertOoxml(payload.ooxml, Word.InsertLocation.start)
        : body.insertFileFromBase64(payload.base64, Word.InsertLocation.start);
    const control = inserted.insertContentControl();
    tagControl(control, Word);
    for (const old of previous) old.delete(false);
    await context.sync();
  });
}

/**
 * Word merges the last inserted paragraph into the header's own paragraph and
 * keeps that paragraph's style (Header). The header OOXML ends with an empty
 * sentinel for that merge; make it one point tall again.
 */
async function tidyHeaderTail(Word, type, styleName = LETTERHEAD_STYLE_NAME) {
  try {
    await Word.run(async (context) => {
      const last = context.document.sections.getFirst().getHeader(type).paragraphs.getLast();
      last.load("text");
      await context.sync();
      if ((last.text || "").trim() !== "") return;
      try {
        last.style = styleName;
        await context.sync();
      } catch (error) {
        console.warn("Letterhead style was not applied to the last header paragraph.", error);
      }
      last.spaceBefore = 0;
      last.spaceAfter = 0;
      last.lineSpacing = 1;
      last.font.size = 1;
      await context.sync();
    });
  } catch (error) {
    console.warn("Could not tidy the last header paragraph.", error);
  }
}

/**
 * Word session used by the ribbon commands.
 * Page setup and headers are used where Word supports them. On Word for the
 * web the letterhead is inserted at the start of the letter, unless the
 * letter can be given a real first-page header without dropping comments,
 * notes, revisions, or content controls. The document is not uploaded.
 */
export function createSession({ Word, Office }) {
  return {
    async tryEnableDifferentFirstPage() {
      try {
        await Word.run(async (context) => {
          const section = context.document.sections.getFirst();
          section.pageSetup.differentFirstPageHeaderFooter = true;
          await context.sync();
        });
      } catch (error) {
        console.warn("Different first page is not available in this Word.", error);
        return false;
      }
      try {
        await Word.run(async (context) => {
          const section = context.document.sections.getFirst();
          section.pageSetup.headerDistance = HEADER_DISTANCE_POINTS;
          await context.sync();
        });
      } catch (error) {
        console.warn("Header distance was left as the document already had it.", error);
      }
      return true;
    },

    /**
     * true when the first section's header distance reads back as the
     * template's 0.36 in, false when it reads back as something else, null
     * when Word cannot report it (Word on the web). The 12/16 web check saved
     * header="720" after the add-in had written 25.9 pt.
     */
    async headerDistanceIsTemplate() {
      try {
        return await Word.run(async (context) => {
          const setup = context.document.sections.getFirst().pageSetup;
          setup.load("headerDistance");
          await context.sync();
          const value = Number(setup.headerDistance);
          if (!Number.isFinite(value)) return null;
          return Math.abs(value - HEADER_DISTANCE_POINTS) < 0.6;
        });
      } catch (error) {
        console.warn("Could not read the header distance.", error);
        return null;
      }
    },

    /** Page width and side margins of the first section, in twips. */
    async firstSectionPageTwips() {
      try {
        const box = await Word.run(async (context) => {
          const setup = context.document.sections.getFirst().pageSetup;
          setup.load("pageWidth,leftMargin,rightMargin");
          await context.sync();
          return {
            pageWidth: Number(setup.pageWidth),
            left: Number(setup.leftMargin),
            right: Number(setup.rightMargin),
          };
        });
        const twips = (points) => (Number.isFinite(points) && points > 0 ? Math.round(points * 20) : NaN);
        const page = { pageWidth: twips(box.pageWidth), left: twips(box.left), right: twips(box.right) };
        if ([page.pageWidth, page.left, page.right].every(Number.isFinite)) return page;
      } catch (error) {
        // Word on the web: read the section from the package instead.
      }
      try {
        if (!Office.context.document.getFileAsync || !Office.FileType) return { pageWidth: NaN, left: NaN, right: NaN };
        const bytes = await readCompressedDocument(Office);
        if (!bytes || bytes.byteLength === 0 || bytes.byteLength > MAX_PEEK_BYTES) return { pageWidth: NaN, left: NaN, right: NaN };
        const entries = await readAllEntries(bytes);
        const doc = entries.find((entry) => entry.name === "word/document.xml");
        return doc ? firstSectionPageBox(new TextDecoder().decode(doc.data)) : { pageWidth: NaN, left: NaN, right: NaN };
      } catch (error) {
        console.warn("Could not read the page size.", error);
        return { pageWidth: NaN, left: NaN, right: NaN };
      }
    },

    /** Left margin of the first section in twips, or NaN. */
    async firstSectionLeftMarginTwips() {
      try {
        const points = await Word.run(async (context) => {
          const setup = context.document.sections.getFirst().pageSetup;
          setup.load("leftMargin");
          await context.sync();
          return Number(setup.leftMargin);
        });
        if (Number.isFinite(points) && points > 0) return Math.round(points * 20);
      } catch (error) {
        // Word on the web: read it from the package instead.
      }
      try {
        if (!Office.context.document.getFileAsync || !Office.FileType) return NaN;
        const bytes = await readCompressedDocument(Office);
        if (!bytes || bytes.byteLength === 0 || bytes.byteLength > MAX_PEEK_BYTES) return NaN;
        const entries = await readAllEntries(bytes);
        const doc = entries.find((entry) => entry.name === "word/document.xml");
        return doc ? firstSectionLeftMargin(new TextDecoder().decode(doc.data)) : NaN;
      } catch (error) {
        console.warn("Could not read the left margin.", error);
        return NaN;
      }
    },

    async peekDifferentFirstPage() {
      try {
        if (!Office.context.document.getFileAsync || !Office.FileType) return null;
        const bytes = await readCompressedDocument(Office);
        if (!bytes || bytes.byteLength === 0 || bytes.byteLength > MAX_PEEK_BYTES) return null;
        return await firstSectionHasTitlePg(bytes);
      } catch (error) {
        console.warn("Could not check Different First Page.", error);
        return null;
      }
    },

    /**
     * Word for the web: put the letterhead in a real first-page header.
     * Reads the open document, adds titlePg and a first-page header at 518 twips
     * (including when Different First Page is already on at some other
     * distance), and puts that copy back with Document.insertFileFromBase64
     * Replace. Styles and paragraph spacing are imported; Microsoft drops
     * them otherwise. Document settings are not preserved by that API, and
     * there is no option for comments, notes, or revisions, so those letters
     * are left untouched. Returns false when Replace cannot be done safely.
     */
    async installFirstPageLetterhead(payload) {
      try {
        const req = Office.context && Office.context.requirements;
        if (!req || !req.isSetSupported("WordApi", "1.5")) return false;
        if (!payload.header || !Office.context.document.getFileAsync || !Office.FileType) return false;
        if (await trackChangesOn(Word)) {
          console.warn("Track changes is on, so the letterhead stays in the body.");
          return false;
        }
        await saveBeforeRead(Word);
        const current = await readCompressedDocument(Office);
        if (!current || current.byteLength === 0 || current.byteLength > MAX_REPLACE_BYTES) return false;
        const entries = await readAllEntries(current);
        const blocked = replaceBlockedReason(entries);
        if (blocked) {
          console.warn("The letter has " + blocked + ", so it will not be replaced.");
          return false;
        }
        if (!req.isSetSupported("WordApi", "1.6") && entries.some((entry) => entry.name.startsWith("customXml/"))) {
          console.warn("Custom XML cannot be imported in this Word, so the letter will not be replaced.");
          return false;
        }
        const logo = await logoFromPayload(payload);
        const options = fileInsertOptions(req);
        for (const withoutLinks of [false, true]) {
          const next = await addFirstPageLetterhead(current, payload.header, logo, {
            withoutLinks,
            continuationXml: payload.continuation && payload.continuation.xml,
          });
          if (next.byteLength > MAX_REPLACE_BYTES) return false;
          try {
            await Word.run(async (context) => {
              context.document.insertFileFromBase64(bytesToBase64(next), Word.InsertLocation.replace, options);
              await context.sync();
            });
            return true;
          } catch (error) {
            console.warn(withoutLinks ? "Replace with the letterhead header failed." : "Replace failed; retrying without e-mail links.", error);
          }
        }
        return false;
      } catch (error) {
        console.warn("Could not place the letterhead in the first-page header.", error);
        return false;
      }
    },

    async replaceHeader(kind, payload, options = {}) {
      const type = headerType(Word, kind);
      const continuation = options.continuation === true;
      try {
        const ooxml = continuation
          ? ooxmlForContinuationRange(payload.ooxml, options.page)
          : ooxmlForHeaderRange(payload.ooxml, Number(options.leftTwips));
        await Word.run(async (context) => {
          const header = context.document.sections.getFirst().getHeader(type);
          header.getRange().insertOoxml(ooxml, Word.InsertLocation.replace);
          await context.sync();
        });
        await tidyHeaderTail(Word, type, continuation ? CONTINUATION_STYLE_NAME : LETTERHEAD_STYLE_NAME);
        return;
      } catch (error) {
        console.warn("insertOoxml did not apply the letterhead; trying the docx package.", error);
      }
      if (continuation && payload.xml) {
        const xml = continuationHeaderXml(payload.xml, options.page);
        const bytes = await continuationInsertBytes(xml);
        await Word.run(async (context) => {
          const header = context.document.sections.getFirst().getHeader(type);
          header.getRange().insertFileFromBase64(bytesToBase64(bytes), Word.InsertLocation.replace);
          await context.sync();
        });
        return;
      }
      await Word.run(async (context) => {
        const header = context.document.sections.getFirst().getHeader(type);
        header.getRange().insertFileFromBase64(payload.base64, Word.InsertLocation.replace);
        await context.sync();
      });
    },

    async headerText(kind) {
      const type = headerType(Word, kind);
      return Word.run(async (context) => {
        const range = context.document.sections.getFirst().getHeader(type).getRange();
        range.load("text");
        await context.sync();
        return range.text || "";
      });
    },

    async clearHeader(kind) {
      const type = headerType(Word, kind);
      try {
        await Word.run(async (context) => {
          const header = context.document.sections.getFirst().getHeader(type);
          header.getRange().insertOoxml(EMPTY_HEADER_OOXML, Word.InsertLocation.replace);
          await context.sync();
        });
        return;
      } catch (error) {
        console.warn("Could not replace the header with an empty paragraph.", error);
      }
      await Word.run(async (context) => {
        context.document.sections.getFirst().getHeader(type).clear();
        await context.sync();
      });
    },

    async upsertBodyLetterhead(payload) {
      try {
        await placeBodyLetterhead(Word, payload, "ooxml");
        return;
      } catch (error) {
        console.warn("Flat OPC was not inserted at the top of the letter.", error);
      }
      await placeBodyLetterhead(Word, payload, "base64");
    },

    async removeBodyLetterhead() {
      return Word.run(async (context) => {
        const controls = context.document.contentControls.getByTag(LETTERHEAD_TAG);
        controls.load("items");
        await context.sync();
        const found = controls.items.slice();
        for (const control of found) control.delete(false);
        if (found.length) await context.sync();
        return found.length > 0;
      });
    },
  };
}

export { isEmptyHeader, isLetterhead };
