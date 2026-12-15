import assert from "node:assert/strict";
import test from "node:test";
import { insertLetterhead, removeLetterhead } from "../src/addin/apply.js";
import { isEmptyHeader, isLetterhead } from "../src/addin/detect.js";

const payload = { ooxml: "<pkg>letterhead</pkg>", base64: "UEs=" };

function session(options = {}) {
  const headers = {
    FirstPage: options.first || "",
    Primary: options.primary || "",
  };
  const calls = [];
  return {
    calls,
    headers,
    bodyLetterhead: options.bodyLetterhead ?? false,
    async tryEnableDifferentFirstPage() {
      calls.push("enable");
      return options.enable ?? true;
    },
    async peekDifferentFirstPage() {
      calls.push("peek");
      return Object.prototype.hasOwnProperty.call(options, "peek") ? options.peek : false;
    },
    async replaceHeader(kind, given) {
      calls.push("replace:" + kind);
      assert.equal(given, payload);
      headers[kind] = "29 Walter Hammond Place KAPADIA";
    },
    async headerText(kind) {
      calls.push("text:" + kind);
      return headers[kind];
    },
    async clearHeader(kind) {
      calls.push("clear:" + kind);
      headers[kind] = "";
    },
    async upsertBodyLetterhead(given) {
      calls.push("body-upsert");
      assert.equal(given, payload);
      this.bodyLetterhead = true;
    },
    async removeBodyLetterhead() {
      calls.push("body-remove");
      const had = this.bodyLetterhead;
      this.bodyLetterhead = false;
      return had;
    },
  };
}

test("detects this letterhead and ignores the page-2 running header", () => {
  assert.equal(isLetterhead("29 Walter Hammond Place, Waldwick\nTEJAS S. KAPADIA PC"), true);
  assert.equal(isLetterhead("LAW OFFICES OF TEJAS S. KAPADIA PC Page 2"), false);
  assert.equal(isLetterhead("Dear client"), false);
  assert.equal(isLetterhead(""), false);
  assert.equal(isEmptyHeader(""), true);
  assert.equal(isEmptyHeader("\r\n"), true);
  assert.equal(isEmptyHeader("Page 2"), false);
});

test("desktop insert uses the first-page header and clears a duplicate on the primary header", async () => {
  const host = session({
    enable: true,
    primary: "29 Walter Hammond Place KAPADIA",
    bodyLetterhead: true,
  });
  const result = await insertLetterhead(host, payload);
  assert.deepEqual(result, { placement: "first-page", differentFirstPage: true });
  assert.deepEqual(host.calls, ["enable", "replace:FirstPage", "text:Primary", "clear:Primary", "body-remove"]);
  assert.equal(host.headers.Primary, "");
  assert.equal(host.headers.FirstPage.includes("29 Walter Hammond Place"), true);
  assert.equal(host.bodyLetterhead, false);
});

test("a running header without the street address is left on later pages", async () => {
  const host = session({
    enable: true,
    primary: "LAW OFFICES OF TEJAS S. KAPADIA PC Page 2",
  });
  await insertLetterhead(host, payload);
  assert.equal(host.calls.includes("clear:Primary"), false);
  assert.equal(host.headers.Primary, "LAW OFFICES OF TEJAS S. KAPADIA PC Page 2");
});

test("when Different First Page cannot be turned on, the letterhead is placed at the start of the letter", async () => {
  const host = session({
    enable: false,
    peek: false,
    primary: "LAW OFFICES OF TEJAS S. KAPADIA PC Page 2",
    first: "29 Walter Hammond Place KAPADIA",
  });
  const result = await insertLetterhead(host, payload);
  assert.deepEqual(result, { placement: "body-first-page", differentFirstPage: false });
  assert.deepEqual(host.calls, [
    "enable",
    "peek",
    "body-upsert",
    "text:FirstPage",
    "clear:FirstPage",
    "text:Primary",
  ]);
  assert.equal(host.bodyLetterhead, true);
  assert.equal(host.headers.FirstPage, "");
  assert.equal(host.headers.Primary, "LAW OFFICES OF TEJAS S. KAPADIA PC Page 2");
});

test("an unknown page-setup state still puts one visible letterhead on page 1", async () => {
  const host = session({ enable: false, peek: null });
  const result = await insertLetterhead(host, payload);
  assert.equal(result.placement, "body-first-page");
  assert.equal(result.differentFirstPage, "unknown");
  assert.equal(host.calls.includes("replace:Primary"), false);
  assert.equal(host.calls.includes("replace:FirstPage"), false);
  assert.equal(host.bodyLetterhead, true);
});

test("a second insert on the web replaces the letterhead block", async () => {
  const host = session({ enable: false, peek: false });
  await insertLetterhead(host, payload);
  await insertLetterhead(host, payload);
  assert.equal(host.calls.filter((call) => call === "body-upsert").length, 2);
  assert.equal(host.calls.includes("replace:Primary"), false);
});

test("a second insert replaces the first-page header instead of adding another copy", async () => {
  const host = session({ enable: true });
  await insertLetterhead(host, payload);
  await insertLetterhead(host, payload);
  assert.equal(host.calls.filter((call) => call === "replace:FirstPage").length, 2);
  assert.equal(host.headers.FirstPage, "29 Walter Hammond Place KAPADIA");
});

test("remove clears only headers that contain this letterhead", async () => {
  const host = session({
    first: "29 Walter Hammond Place KAPADIA",
    primary: "CONFIDENTIAL DRAFT",
  });
  const result = await removeLetterhead(host);
  assert.deepEqual(result, { removed: true });
  assert.equal(host.headers.FirstPage, "");
  assert.equal(host.headers.Primary, "CONFIDENTIAL DRAFT");
});

test("remove reports when the letterhead is not there", async () => {
  const host = session({ first: "Some other header", primary: "" });
  const result = await removeLetterhead(host);
  assert.deepEqual(result, { removed: false });
  assert.equal(host.calls.includes("clear:FirstPage"), false);
  assert.equal(host.calls[0], "body-remove");
});

test("remove clears a letterhead block at the top of the letter", async () => {
  const host = session({ bodyLetterhead: true, primary: "CONFIDENTIAL DRAFT" });
  const result = await removeLetterhead(host);
  assert.deepEqual(result, { removed: true });
  assert.equal(host.bodyLetterhead, false);
  assert.equal(host.headers.Primary, "CONFIDENTIAL DRAFT");
});
