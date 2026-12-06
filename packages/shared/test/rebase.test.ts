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
