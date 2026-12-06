import { expect, test } from "vitest";
import { decideFlag, decideOps } from "../src/word/editor/decide";

test("decideOps returns the ops unchanged, rebases, or conflicts", () => {
  const baseText = "Customer shall pay within thirty (30) days.";
  const ops = [{ start: 26, end: 32, insert: "forty-five" }];
  expect(decideOps({ baseText, live: baseText, ops, mode: "rebase" })).toEqual({ kind: "ops", ops });
  expect(decideOps({ baseText, live: "The " + baseText, ops, mode: "rebase" })).toEqual({ kind: "ops", ops: [{ start: 30, end: 36, insert: "forty-five" }] });
  const touching = baseText.replace("within thirty", "within  thirty"); // inserted space right before the op
  expect(decideOps({ baseText, live: touching, ops, mode: "rebase" })).toEqual({ kind: "conflict" });
  expect(decideOps({ baseText, live: touching, ops, mode: "reanchor" })).toEqual({ kind: "ops", ops: [{ start: 27, end: 33, insert: "forty-five" }] });
});
test("decideOps re-anchoring conflicts once the op's text is gone", () => {
  const baseText = "Customer shall pay within thirty (30) days.";
  const ops = [{ start: 26, end: 32, insert: "forty-five" }];
  expect(decideOps({ baseText, live: "Customer shall pay within sixty (60) days.", ops, mode: "reanchor" })).toEqual({ kind: "conflict" });
});
test("decideFlag conflicts once the quote is gone", () => {
  expect(decideFlag("renews automatically", "renews automatically")).toBe("ok");
  expect(decideFlag("renews yearly", "renews automatically")).toBe("conflict");
});
test("decideOps conflicts rather than writing into a number the lawyer extended", () => {
  const ops = [{ start: 0, end: 2, insert: "45" }];
  expect(decideOps({ baseText: "30 days after notice.", live: "130 days after notice.", ops, mode: "reanchor" })).toEqual({ kind: "conflict" });
  expect(decideOps({ baseText: "30 days after notice.", live: "130 days after notice.", ops, mode: "rebase" })).toEqual({ kind: "conflict" });
});
