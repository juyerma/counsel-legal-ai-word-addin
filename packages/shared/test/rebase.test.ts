import { expect, test } from "vitest";
import { reanchorOps, rebaseOps } from "../src/text/rebase";

const rbBase = "Customer shall pay within thirty (30) days. Late amounts bear interest.";
const rbOps = [{ start: 26, end: 32, insert: "forty-five" }];
test("shifts ops past an earlier lawyer edit", () => {
  expect(rebaseOps(rbBase, "The " + rbBase, rbOps)).toEqual({ ok: true, ops: [{ start: 30, end: 36, insert: "forty-five" }] });
});
test("keeps ops before a later lawyer edit", () => {
  expect(rebaseOps(rbBase, rbBase.replace("bear interest", "bear 2% interest"), rbOps)).toEqual({ ok: true, ops: rbOps });
});
test("conflicts when the lawyer changed the same words", () => {
  expect(rebaseOps(rbBase, rbBase.replace("thirty (30)", "sixty (60)"), rbOps)).toEqual({ ok: false });
});
test("conflicts within the 1-character margin", () => {
  expect(rebaseOps(rbBase, rbBase.replace("thirty ", "thirty, "), rbOps)).toEqual({ ok: false });
});
test("reanchorOps finds the changed words again in rewritten text", () => {
  const b = "Pay within thirty (30) days.";
  const ops = [{ start: 11, end: 17, insert: "forty-five" }, { start: 19, end: 21, insert: "45" }];
  const live = "Customer must pay within thirty (30) days of invoice.";
  expect(reanchorOps(b, live, ops)).toEqual([{ start: 25, end: 31, insert: "forty-five" }, { start: 33, end: 35, insert: "45" }]);
});
test("reanchorOps gives up when a change is ambiguous or gone", () => {
  expect(reanchorOps("Pay in thirty days.", "thirty or thirty days", [{ start: 7, end: 13, insert: "sixty" }])).toBeUndefined();
  expect(reanchorOps("Pay in thirty days.", "Pay in sixty days.", [{ start: 7, end: 13, insert: "ninety" }])).toBeUndefined();
});
test("reanchorOps won't fall back to a lone punctuation mark", () => {
  const ops = [{ start: 17, end: 18, insert: ";" }];
  expect(reanchorOps("Pay within thirty, (30) days.", "Payment is due by June 1, 2027.", ops)).toBeUndefined();
});
test("reanchorOps won't fall back to part of a word", () => {
  const ops = [{ start: 19, end: 21, insert: "45" }];
  expect(reanchorOps("Pay within thirty (30) days.", "Payment is due by 2030.", ops)).toBeUndefined();
});
test("reanchorOps counts only whole-token matches when falling back", () => {
  const ops = [{ start: 19, end: 21, insert: "45" }];
  expect(reanchorOps("Pay within thirty (30) days.", "Pay in 30 days, due by 2030.", ops)).toEqual([{ start: 7, end: 9, insert: "45" }]);
});
test("reanchorOps re-anchors by context where the changed words alone are ambiguous", () => {
  const b = "Customer pays in 30 days; refunds within 30 days.";
  const ops = [{ start: 41, end: 43, insert: "45" }];
  const live = "The customer pays in 30 days; refunds within 30 days.";
  expect(reanchorOps(b, live, ops)).toEqual([{ start: 45, end: 47, insert: "45" }]);
});
test("reanchorOps won't re-anchor into a number the lawyer extended at the paragraph start", () => {
  const ops = [{ start: 0, end: 2, insert: "45" }];
  expect(reanchorOps("30 days after notice.", "130 days after notice.", ops)).toBeUndefined();
});
test("reanchorOps won't re-anchor into a number the lawyer extended at the paragraph end", () => {
  const ops = [{ start: 11, end: 14, insert: "450" }];
  expect(reanchorOps("See Clause 300", "See Clause 3001", ops)).toBeUndefined();
});
