import { firstSectionHasTitlePg } from "./zip-read.js";
import { isEmptyHeader, isLetterhead } from "./detect.js";

/** 518 twips, the template's distance from the page edge to the header. */
export const HEADER_DISTANCE_POINTS = 25.9;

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

/**
 * Word session used by the ribbon commands.
 * Writes section page setup and headers only. It does not read or write the letter body.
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
  };
}

export { isEmptyHeader, isLetterhead };
