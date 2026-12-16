import { isLetterhead } from "./detect.js";

/**
 * Puts the letterhead on page 1 only.
 *
 * Word for Windows and Word for Mac can turn on Different First Page, and a
 * document that already has it keeps the real first-page header. Word on the
 * web has no page-setup API, and importing OOXML drops w:titlePg, so the
 * letterhead is inserted at the start of the letter instead of into the
 * repeating header. That insert is anchored to the page at the template's
 * header position, so it does not sit down at the top margin. Existing
 * letter paragraphs are left in place.
 *
 * @param {object} session
 * @param {{ ooxml: string, base64: string }} payload
 */
export async function insertLetterhead(session, payload) {
  if (!payload || !payload.ooxml || !payload.base64) {
    throw new Error("Letterhead payload is missing.");
  }

  const enabled = await session.tryEnableDifferentFirstPage();
  const known = enabled ? true : await session.peekDifferentFirstPage();

  if (known === true) {
    await session.replaceHeader("FirstPage", payload);
    const primary = await session.headerText("Primary");
    if (isLetterhead(primary)) await session.clearHeader("Primary");
    await session.removeBodyLetterhead();
    return { placement: "first-page", differentFirstPage: true };
  }

  await session.upsertBodyLetterhead(payload);
  for (const kind of ["FirstPage", "Primary"]) {
    const text = await session.headerText(kind);
    if (isLetterhead(text)) await session.clearHeader(kind);
  }
  return {
    placement: "body-first-page",
    differentFirstPage: known === false ? false : "unknown",
  };
}

/**
 * Clears this firm's letterhead from the first-page header, the repeating
 * header, and the block at the top of the letter. Other header text stays.
 * @param {object} session
 */
export async function removeLetterhead(session) {
  let removed = await session.removeBodyLetterhead();
  for (const kind of ["FirstPage", "Primary"]) {
    const text = await session.headerText(kind);
    if (isLetterhead(text)) {
      await session.clearHeader(kind);
      removed = true;
    }
  }
  return { removed };
}
