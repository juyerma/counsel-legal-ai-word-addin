import { describe, expect, test } from "vitest";
import {
  EditOp,
  ReadParagraphsArgs,
  ReadParagraphsResult,
  RunEvent,
  SearchDocumentArgs,
  StartRunRequest,
  Suggestion,
} from "../src/contract";

const host = { app: "word", platform: "Mac", build: "16.0", capabilities: {} };
const paragraph = { pid: "p1", ordinal: 0, text: "Pay within thirty (30) days.", inTable: false,
  flags: { trackedChanges: false, lockedControl: false } };
const ok = { id: "r-s1", runId: "r", kind: "edit", title: "Net 45", risk: "low", riskTags: [], pid: "p1",
  ordinal: 0, quote: "thirty (30)", baseText: paragraph.text, ops: [{ start: 11, end: 17, insert: "forty-five" }] };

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
test("StartRunRequest defaults sourceIds and caps the prompt", () => {
  const req = { prompt: "Conform this", snapshot: { kind: "word", paragraphs: [paragraph], selectedPids: [] }, host };
  expect(StartRunRequest.parse(req).sourceIds).toEqual([]);
  expect(StartRunRequest.safeParse({ ...req, prompt: "x".repeat(4001) }).success).toBe(false);
});
test("Suggestion rejects ops outside baseText, overlapping ops and a quote not in baseText", () => {
  expect(Suggestion.safeParse(ok).success).toBe(true);
  expect(Suggestion.safeParse({ ...ok, ops: [{ start: 11, end: 99, insert: "x" }] }).success).toBe(false);
  expect(Suggestion.safeParse({ ...ok, ops: [{ start: 11, end: 17, insert: "a" }, { start: 15, end: 20, insert: "b" }] }).success).toBe(false);
  expect(Suggestion.safeParse({ ...ok, quote: "sixty" }).success).toBe(false);
});
test("a flag has no ops and an edit has at least one", () => {
  expect(Suggestion.safeParse({ ...ok, kind: "flag", ops: [] }).success).toBe(true);
  expect(Suggestion.safeParse({ ...ok, kind: "flag" }).success).toBe(false);
  expect(Suggestion.safeParse({ ...ok, ops: [] }).success).toBe(false);
});
test("RunEvent accepts suggestion events and run.started without mode", () => {
  expect(RunEvent.safeParse({ type: "suggestion", suggestion: ok }).success).toBe(true);
  expect(RunEvent.safeParse({ type: "run.started", runId: "r", agentId: "term-sheet-conformer", provider: "mock" }).success).toBe(true);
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
