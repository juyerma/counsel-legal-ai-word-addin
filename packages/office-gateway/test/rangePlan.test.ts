import { expect, test } from "vitest";
import { diffWords } from "@counsel/shared";
import { planRangeOps } from "../src/word/editor/rangePlan";

test("picks the quoted occurrence", () => {
  const live = "within thirty (30) days, or thirty (30) days after notice";
  expect(planRangeOps(live, [{ start: 28, end: 34, insert: "sixty" }])).toEqual([{ kind: "replace", search: "thirty", nth: 1, insert: "sixty" }]);
});
test("a pure insertion anchors on the preceding word", () => {
  expect(planRangeOps("pay within days", [{ start: 11, end: 11, insert: "thirty " }])).toEqual([
    { kind: "insertAfter", search: "within ", nth: 0, insert: "thirty " }]);
});
test("an insertion at offset 0 inserts at the start", () =>
  expect(planRangeOps("days", [{ start: 0, end: 0, insert: "Thirty " }])).toEqual([{ kind: "insertAtStart", insert: "Thirty " }]));
test("widens whitespace-only deletions", () =>
  expect(planRangeOps("thirty  days", [{ start: 6, end: 8, insert: " " }])).toEqual([
    { kind: "replace", search: "thirty  ", nth: 0, insert: "thirty " }]));
test("widens ops touching NBSP and counts NBSP as a space", () => {
  expect(planRangeOps("thirty\u00a0(30) days", [{ start: 6, end: 7, insert: " " }])).toEqual([
    { kind: "replace", search: "thirty\u00a0", nth: 0, insert: "thirty " }]);
  // Word also matches "thirty " at 0, so the NBSP one is the second match
  expect(planRangeOps("thirty days and thirty\u00a0(30)", [{ start: 22, end: 23, insert: " " }])).toEqual([
    { kind: "replace", search: "thirty\u00a0", nth: 1, insert: "thirty " }]);
});
test("returns undefined for a search containing a tab", () =>
  expect(planRangeOps("Fee:\t$40,000", [{ start: 3, end: 12, insert: ": $42,000" }])).toBeUndefined());
test("returns undefined past 255 characters", () =>
  expect(planRangeOps("x".repeat(300), [{ start: 0, end: 256, insert: "y" }])).toBeUndefined());

test("plans each changed word at its own occurrence", () => {
  const live = "within thirty (30) days, or thirty (30) days after notice";
  expect(
    planRangeOps(live, [
      { start: 15, end: 17, insert: "60" },
      { start: 28, end: 34, insert: "sixty" },
    ]),
  ).toEqual([
    { kind: "replace", search: "30", nth: 0, insert: "60" },
    { kind: "replace", search: "thirty", nth: 1, insert: "sixty" },
  ]);
});
test("searches a deletion holding a word as-is, even with NBSP", () => {
  const live = "within thirty\u00a0(30) days";
  const planned = planRangeOps(live, diffWords(live, "within sixty (60) days"));
  expect(planned).toBeDefined();
  for (const rangeOp of planned ?? []) {
    expect(rangeOp.kind === "insertAtStart" ? "" : rangeOp.search).not.toContain("within");
  }
  const heading = "Fees\u00a0and\u00a0Payment";
  expect(planRangeOps(heading, diffWords(heading, "Charges"))).toEqual([
    { kind: "replace", search: "Fees\u00a0and\u00a0Payment", nth: 0, insert: "Charges" }]);
});
test("widens punctuation-only deletions", () =>
  expect(planRangeOps("thirty, days", [{ start: 6, end: 7, insert: "" }])).toEqual([
    { kind: "replace", search: "thirty,", nth: 0, insert: "thirty" }]));

test("merges ops whose search ranges would overlap", () => {
  expect(
    planRangeOps("within thirty  days", [
      { start: 7, end: 13, insert: "sixty" },
      { start: 13, end: 14, insert: "" },
    ]),
  ).toEqual([{ kind: "replace", search: "thirty ", nth: 0, insert: "sixty" }]);
  expect(
    planRangeOps("pay within days", [
      { start: 4, end: 10, insert: "inside" },
      { start: 11, end: 11, insert: "thirty " },
    ]),
  ).toEqual([{ kind: "replace", search: "within ", nth: 0, insert: "inside thirty " }]);
});
test("widens right when no word precedes the op", () => {
  expect(planRangeOps("  thirty days", [{ start: 0, end: 2, insert: "" }])).toEqual([
    { kind: "replace", search: "  thirty", nth: 0, insert: "thirty" }]);
  expect(planRangeOps("  days", [{ start: 2, end: 2, insert: "thirty " }])).toEqual([
    { kind: "replace", search: "days", nth: 0, insert: "thirty days" }]);
});
test("returns undefined for an anchor across a line break", () =>
  expect(planRangeOps("Notice\u000bdays", [{ start: 7, end: 7, insert: "ten " }])).toBeUndefined());
test("counts Word's caret escaping toward the 255-character limit", () =>
  expect(planRangeOps("^".repeat(200), [{ start: 0, end: 200, insert: "" }])).toBeUndefined());
test("returns undefined when Word's non-overlapping matches skip the occurrence", () =>
  expect(planRangeOps("aaa", [{ start: 1, end: 3, insert: "b" }])).toBeUndefined());
test("returns undefined for ops that don't fit the live text", () => {
  expect(planRangeOps("days", [{ start: 2, end: 9, insert: "" }])).toBeUndefined();
  expect(planRangeOps("thirty days", [{ start: 0, end: 6, insert: "" }, { start: 3, end: 8, insert: "" }])).toBeUndefined();
});
