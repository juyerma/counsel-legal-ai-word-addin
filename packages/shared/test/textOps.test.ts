import { expect, test } from "vitest";
import { applyOps, diffWords, invertOps } from "../src/text/ops";
import { tokenize } from "../src/text/tokens";

test("tokenize splits words, whitespace runs and single punctuation", () => {
  expect(tokenize("Party’s cap (30)").map((t) => t.text)).toEqual(["Party’s", " ", "cap", " ", "(", "30", ")"]);
  expect(tokenize("a  b").map((t) => [t.start, t.end, t.word])).toEqual([[0, 1, true], [1, 3, false], [3, 4, true]]);
});
test("diffWords replaces only the changed words", () => {
  expect(diffWords("within thirty (30) days", "within forty-five (45) days")).toEqual([
    { start: 7, end: 13, insert: "forty-five" },
    { start: 15, end: 17, insert: "45" },
  ]);
});
test("diffWords of equal texts is empty", () => expect(diffWords("same text", "same text")).toEqual([]));
test("applyOps then invertOps restores the base", () => {
  const base = "within thirty (30) days";
  const ops = diffWords(base, "within forty-five (45) days");
  expect(applyOps(base, ops)).toBe("within forty-five (45) days");
  expect(applyOps(applyOps(base, ops), invertOps(base, ops))).toBe(base);
});
