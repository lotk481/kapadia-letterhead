import { isLetterhead } from "./detect.js";

/**
 * Puts the letterhead in the first-page header.
 * Does not write the document body. Page setup is attempted first so later
 * pages keep whatever header they already have.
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

  await session.replaceHeader("FirstPage", payload);

  if (known === true) {
    const primary = await session.headerText("Primary");
    if (isLetterhead(primary)) {
      await session.clearHeader("Primary");
    }
    return { placement: "first-page", differentFirstPage: true };
  }

  return {
    placement: "needs-title-page",
    differentFirstPage: known === false ? false : "unknown",
  };
}

/**
 * Clears a header only when it contains this firm's letterhead.
 * @param {object} session
 */
export async function removeLetterhead(session) {
  let removed = false;
  for (const kind of ["FirstPage", "Primary"]) {
    const text = await session.headerText(kind);
    if (isLetterhead(text)) {
      await session.clearHeader(kind);
      removed = true;
    }
  }
  return { removed };
}
