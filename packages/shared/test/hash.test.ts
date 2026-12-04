import { expect, test } from "vitest";
import { hashText } from "../src/text/hash";

test("FNV-1a 64 known vectors", () => {
  expect(hashText("")).toBe("cbf29ce484222325");
  expect(hashText("a")).toBe("af63dc4c8601ec8c");
});
test("raw text is hashed exactly (no NBSP/CRLF normalization)", () => {
  expect(hashText("a\u00a0b")).not.toBe(hashText("a b"));
  expect(hashText("x\r\n")).not.toBe(hashText("x\n"));
});
test("handles astral and CJK text deterministically", () => {
  expect(hashText("契約 🖋")).toBe(hashText("契約 🖋"));
  expect(hashText("契約 🖋")).toMatch(/^[0-9a-f]{16}$/);
});
test("hashes UTF-16 code units, not UTF-8 bytes", () => {
  // Reference value from an independent Python FNV-1a over the string's UTF-16 code units;
  // a UTF-8 byte implementation gives c3762a748e3148fb.
  expect(hashText("契約 🖋")).toBe("cbf3a4129b85959c");
});
