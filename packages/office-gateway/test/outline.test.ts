import { expect, test } from "vitest";
import { buildOutline, type OutlineSource } from "../src/word/outline";
import { escapeWordSearch } from "../src/word/searchEscape";
import { searchSnippet } from "../src/word/snippet";

const LONG = "Confidential Information means all information disclosed by either party, in any form, that is marked confidential or would reasonably be understood to be confidential.";

const sources: OutlineSource[] = [
  { pid: "a", ordinal: 0, text: "Mutual Non-Disclosure Agreement between the parties named below", styleBuiltIn: "Heading1", style: "Heading 1" },
  { pid: "b", ordinal: 1, text: "This Agreement is made on the date below.", styleBuiltIn: "Normal", style: "Normal" },
  { pid: "c", ordinal: 2, text: "Definitions", styleBuiltIn: "Heading2", style: "Heading 2", listLevel: 0, listString: "1." },
  { pid: "d", ordinal: 3, text: LONG, styleBuiltIn: "Normal", style: "Normal", listLevel: 1, listString: "1.1" },
  { pid: "e", ordinal: 4, text: "a level-2 sub-clause", styleBuiltIn: "Normal", style: "Normal", listLevel: 2, listString: "(a)" },
  { pid: "f", ordinal: 5, text: "Schedule A", styleBuiltIn: "Other", style: "Heading Schedule" },
  { pid: "g", ordinal: 6, text: "Deepest heading", styleBuiltIn: "Heading9", style: "Heading 9" },
  { pid: "h", ordinal: 7, text: "A body paragraph in a custom style", styleBuiltIn: "Other", style: "Body Clause" },
];

test("headings and level ≤1 list items become outline items with labels", () => {
  expect(buildOutline(sources, 200, 40)).toEqual({
    paragraphCount: 40,
    truncated: false,
    items: [
      { pid: "a", ordinal: 0, label: "Mutual Non-Disclosure Agreement between ", firstLine: sources[0]?.text, level: 0 },
      { pid: "c", ordinal: 2, label: "1.", firstLine: "Definitions", level: 1 },
      { pid: "d", ordinal: 3, label: "1.1", firstLine: LONG.slice(0, 120), level: 1 },
      { pid: "f", ordinal: 5, label: "Schedule A", firstLine: "Schedule A", level: 0 },
      { pid: "g", ordinal: 6, label: "Deepest heading", firstLine: "Deepest heading", level: 8 },
    ],
  });
});

test("maxItems truncates and sets truncated", () => {
  const two = buildOutline(sources, 2, 8);
  expect(two.items.map((i) => i.pid)).toEqual(["a", "c"]);
  expect(two.truncated).toBe(true);
  expect(two.paragraphCount).toBe(8);

  expect(buildOutline(sources, 5, 8).truncated).toBe(false);
});

test('escapeWordSearch("a^b") === "a^^b"', () => {
  expect(escapeWordSearch("a^b")).toBe("a^^b");
  expect(escapeWordSearch("^p and ^^")).toBe("^^p and ^^^^");
  expect(escapeWordSearch("no carets")).toBe("no carets");
});

test("snippet keeps up to 80 characters either side of the hit and at most 200 in all", () => {
  const text = `${"b".repeat(100)}HIT${"a".repeat(100)}`;
  expect(searchSnippet(text, 100, 3)).toBe(`${"b".repeat(80)}HIT${"a".repeat(80)}`);
  expect(searchSnippet("short HIT here", 6, 3)).toBe("short HIT here");

  const long = "x".repeat(300);
  expect(searchSnippet(long, 100, 150)).toHaveLength(200);
});
