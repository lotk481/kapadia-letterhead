/** Street address is unique to the page-1 letterhead. The continuation header does not include it. */
const STREET = "29 Walter Hammond Place";
const CONTINUATION_NAME = "LAW OFFICES OF TEJAS S. KAPADIA PC";

export function isLetterhead(text) {
  const value = String(text || "");
  return value.includes(STREET) && /KAPADIA/i.test(value);
}

/**
 * The pages-2+ header: the firm name, then "Page" and either a page number
 * or a PAGE field, and not the street address.
 */
export function isContinuationHeader(text) {
  const value = String(text || "");
  if (value.includes(STREET) || !value.includes(CONTINUATION_NAME)) return false;
  return /Page\s*(?:\d+|PAGE)\b/i.test(value);
}

export function isEmptyHeader(text) {
  return String(text || "").replace(/\s+/g, "") === "";
}
