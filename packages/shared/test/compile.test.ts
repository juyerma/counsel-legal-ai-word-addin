import { expect, test } from "vitest";
import { compileQuotedEdit } from "../src/text/compile";

const base = "5.2 Customer shall pay each invoice within thirty (30) days of receipt.";
test("compileQuotedEdit offsets ops into the paragraph", () => {
  expect(compileQuotedEdit(base, { find: "thirty (30)", replace: "forty-five (45)" })).toEqual({
    ok: true,
    ops: [{ start: 43, end: 49, insert: "forty-five" }, { start: 51, end: 53, insert: "45" }],
  });
});
test("compileQuotedEdit needs an occurrence when the quote repeats", () => {
  expect(compileQuotedEdit("a b a", { find: "a", replace: "c" })).toEqual({ ok: false, reason: "ambiguous" });
  expect(compileQuotedEdit("a b a", { find: "a", replace: "c", occurrence: 2 })).toEqual({
    ok: true, ops: [{ start: 4, end: 5, insert: "c" }],
  });
});
test("compileQuotedEdit failures", () => {
  expect(compileQuotedEdit("a b", { find: "", replace: "c" })).toEqual({ ok: false, reason: "empty_find" });
  expect(compileQuotedEdit("a b", { find: "z", replace: "c" })).toEqual({ ok: false, reason: "not_found" });
  expect(compileQuotedEdit("a b a", { find: "a", replace: "c", occurrence: 3 })).toEqual({ ok: false, reason: "not_found" });
  expect(compileQuotedEdit("a b", { find: "a", replace: "a" })).toEqual({ ok: false, reason: "no_change" });
});
