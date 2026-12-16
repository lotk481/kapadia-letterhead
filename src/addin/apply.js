import { isLetterhead } from "./detect.js";

/**
 * Puts the letterhead on page 1 only.
 *
 * Word for Windows and Word for Mac can turn on Different First Page, and a
 * document that already has it keeps the real first-page header. Word on the
 * web has no page-setup API, and importing OOXML drops w:titlePg. When the
 * letter has no comments, notes, tracked changes, or content controls, the
 * add-in adds the template's first-page header (titlePg, header distance 518
 * twips, even if Different First Page was already on at another distance)
 * and puts the copy back with Document.insertFileFromBase64 "Replace".
 * Otherwise the letterhead is inserted at the start of the letter.
 *
 * @param {object} session
 * @param {{ ooxml: string, base64: string }} payload
 */
export async function insertLetterhead(session, payload) {
  if (!payload || !payload.ooxml || !payload.base64) {
    throw new Error("Letterhead payload is missing.");
  }

  const enabled = await session.tryEnableDifferentFirstPage();
  // Word on the web can turn on Different First Page but did not keep the
  // 0.36 in header distance (12/16 check saved header="720"). When the
  // distance cannot be confirmed, prefer the document-replace path, which
  // writes w:header="518" into the section, and fall back to the header range.
  let distance = enabled ? true : null;
  if (enabled && session.headerDistanceIsTemplate) distance = await session.headerDistanceIsTemplate();

  if ((!enabled || distance !== true) && session.installFirstPageLetterhead) {
    // Word on the web: a body block cannot sit in the header area, so put
    // the letterhead in a real first-page header at the template distance.
    const hadBody = await session.removeBodyLetterhead();
    if (await session.installFirstPageLetterhead(payload)) {
      const primary = await session.headerText("Primary");
      if (isLetterhead(primary)) await session.clearHeader("Primary");
      return { placement: "first-page", differentFirstPage: true, method: "document-replace" };
    }
    if (hadBody) console.warn("Re-inserting the body letterhead after the header could not be placed.");
  }

  const known = enabled ? true : await session.peekDifferentFirstPage();

  if (known === true) {
    const leftTwips = session.firstSectionLeftMarginTwips ? await session.firstSectionLeftMarginTwips() : NaN;
    await session.replaceHeader("FirstPage", payload, { leftTwips });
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
