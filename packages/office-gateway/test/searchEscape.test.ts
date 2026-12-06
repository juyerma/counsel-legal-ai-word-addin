import { expect, test } from "vitest";
import { escapeWordSearch } from "../src/word/searchEscape";

test('escapeWordSearch("a^b") === "a^^b"', () => {
  expect(escapeWordSearch("a^b")).toBe("a^^b");
  expect(escapeWordSearch("^p and ^^")).toBe("^^p and ^^^^");
  expect(escapeWordSearch("no carets")).toBe("no carets");
});
