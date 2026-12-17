/** Street address is unique to the page-1 letterhead. The continuation header does not include it. */
const STREET = "29 Walter Hammond Place";
const CONTINUATION_NAME = "LAW OFFICES OF TEJAS S. KAPADIA PC";

export function isLetterhead(text) {
  const value = String(text || "");
  return value.includes(STREET) && /KAPADIA/i.test(value);
}

/**
 * The pages-2+ header: the firm name and the word "Page", and not the street
 * address. Word on the web's range.text omits the PAGE field result, so the
 * text ends at "Page " with no digit.
 */
export function isContinuationHeader(text) {
  const value = String(text || "");
  if (value.includes(STREET) || !value.includes(CONTINUATION_NAME)) return false;
  return /\bPage\b/i.test(value);
}

export function isEmptyHeader(text) {
  // Word on the web's blank 3-column header reports cell markers (\u0007) and
  // paragraph marks, with no visible text.
  return String(text || "").replace(/[\s\u0007\u000b\u00a0]+/g, "") === "";
}
