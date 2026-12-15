/** Street address is unique to this letterhead. The page-2 running header does not include it. */
const STREET = "29 Walter Hammond Place";

export function isLetterhead(text) {
  const value = String(text || "");
  return value.includes(STREET) && /KAPADIA/i.test(value);
}

export function isEmptyHeader(text) {
  return String(text || "").replace(/\s+/g, "") === "";
}
