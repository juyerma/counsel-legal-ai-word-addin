import { describe, expect, test } from "vitest";
import { EditOp, ReadParagraphsArgs, ReadParagraphsResult, RunEvent, SearchDocumentArgs } from "../src/contract";

test("unknown fields are stripped", () => {
  expect(RunEvent.parse({ type: "answer.delta", text: "hi", extra: 1 })).toEqual({ type: "answer.delta", text: "hi" });
});
test("read_paragraphs count is capped at 80", () => {
  expect(ReadParagraphsArgs.safeParse({ fromOrdinal: 0, count: 81 }).success).toBe(false);
  expect(ReadParagraphsArgs.safeParse({ fromOrdinal: 0, count: 80 }).success).toBe(true);
});
test("search query ≤ 255 chars, max ≤ 50, default 20", () => {
  expect(SearchDocumentArgs.safeParse({ query: "x".repeat(256) }).success).toBe(false);
  expect(SearchDocumentArgs.safeParse({ query: "x", max: 51 }).success).toBe(false);
  expect(SearchDocumentArgs.parse({ query: "x" }).max).toBe(20);
});
test("EditOp rejects overlapping or unsorted ops", () => {
  const base = { id: "e1", runId: "r1", kind: "replaceText", pid: "p", baseHash: "0".repeat(16), ordinalHint: 0, risk: "low" };
  expect(EditOp.safeParse({ ...base, ops: [{ start: 0, end: 5, insert: "a" }, { start: 4, end: 6, insert: "b" }] }).success).toBe(false);
  expect(EditOp.safeParse({ ...base, ops: [{ start: 6, end: 7, insert: "" }, { start: 0, end: 1, insert: "" }] }).success).toBe(false);
  expect(EditOp.safeParse({ ...base, ops: [{ start: 0, end: 1, insert: "" }, { start: 1, end: 2, insert: "x" }] }).success).toBe(true);
});
test("ReadParagraphsResult accepts missing entries", () => {
  expect(ReadParagraphsResult.parse({ paragraphs: [{ pid: "p9", missing: true }] }).paragraphs[0]).toEqual({ pid: "p9", missing: true });
});

describe("EditOp variants", () => {
  const common = { id: "e1", runId: "r1", pid: "p1", baseHash: "0123456789abcdef", ordinalHint: 3, risk: "medium" };

  test.each([
    ["replaceText", { ops: [{ start: 0, end: 4, insert: "Seller" }] }],
    ["insertParagraph", { position: "after", text: "New clause.", styleFromPid: "p1", listLevel: 1 }],
    ["deleteParagraph", {}],
    ["setListLevel", { level: 8 }],
    ["applyStyle", { styleBuiltIn: "Heading2" }],
    ["applyStyle", { style: "Clause Body" }],
    ["comment", { rationale: "Consider a cap on liability.", quote: "unlimited liability" }],
  ])("%s parses and keeps its fields", (kind, extra) => {
    const input = { ...common, kind, ...extra };
    expect(EditOp.parse({ ...input, unexpected: true })).toEqual(input);
  });

  test("replaceText needs at least one op, each with end ≥ start", () => {
    const replace = { ...common, kind: "replaceText" };
    expect(EditOp.safeParse({ ...replace, ops: [] }).success).toBe(false);
    expect(EditOp.safeParse({ ...replace, ops: [{ start: 5, end: 4, insert: "" }] }).success).toBe(false);
  });

  test("applyStyle needs styleBuiltIn or style", () => {
    expect(EditOp.safeParse({ ...common, kind: "applyStyle" }).success).toBe(false);
  });

  test("comment needs a rationale (the comment text)", () => {
    expect(EditOp.safeParse({ ...common, kind: "comment", quote: "unlimited liability" }).success).toBe(false);
  });

  test("baseHash must be exactly 16 lowercase hex characters", () => {
    const remove = { ...common, kind: "deleteParagraph" };
    expect(EditOp.safeParse({ ...remove, baseHash: "0123456789abcde" }).success).toBe(false);
    expect(EditOp.safeParse({ ...remove, baseHash: "0123456789abcdef0" }).success).toBe(false);
    expect(EditOp.safeParse({ ...remove, baseHash: "0123456789ABCDEF" }).success).toBe(false);
    expect(EditOp.safeParse({ ...remove, baseHash: "0123456789abcdeg" }).success).toBe(false);
  });
});
