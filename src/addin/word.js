import { firstSectionHasTitlePg } from "./zip-read.js";
import { isEmptyHeader, isLetterhead } from "./detect.js";
import { layoutBodyForWeb } from "../letterhead/web-layout.mjs";

/** 518 twips, the template's distance from the page edge to the header. */
export const HEADER_DISTANCE_POINTS = 25.9;

/** Marks the letterhead block inserted at the top of the letter on Word for the web. */
export const LETTERHEAD_TAG = "KapadiaLaw.Letterhead";

const MAX_PEEK_BYTES = 20 * 1024 * 1024;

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
 * Word session used by the ribbon commands.
 * Page setup and headers are used where Word supports them. On Word for the
 * web the letterhead is inserted at the start of the letter. The existing
 * letter paragraphs are not replaced, and the document is not uploaded.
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

    async replaceHeader(kind, payload) {
      const type = headerType(Word, kind);
      try {
        await Word.run(async (context) => {
          const header = context.document.sections.getFirst().getHeader(type);
          header.getRange().insertOoxml(payload.ooxml, Word.InsertLocation.replace);
          await context.sync();
        });
        return;
      } catch (error) {
        console.warn("insertOoxml did not apply the letterhead; trying the docx package.", error);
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
