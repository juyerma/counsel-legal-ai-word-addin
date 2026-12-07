import { describe, expect, test } from "vitest";
import {
  AgentInfo,
  AnswerRequest,
  ApiError,
  AppliedRecord,
  CreateRunResponse,
  EditOp,
  LibraryDocSummary,
  LibrarySnippet,
  RunEvent,
  StartRunRequest,
  Suggestion,
  SuggestionStatusUpdate,
  Thread,
  ThreadsResponse,
  ThreadSuggestion,
} from "../src/contract";

const host = { app: "word", platform: "Mac", build: "16.0", capabilities: {} };
const paragraph = { pid: "p1", ordinal: 0, text: "Pay within thirty (30) days.", inTable: false,
  flags: { trackedChanges: false, lockedControl: false } };
const ok = { id: "r-s1", runId: "r", kind: "edit", title: "Net 45", risk: "low", riskTags: [], pid: "p1",
  ordinal: 0, quote: "thirty (30)", baseText: paragraph.text, ops: [{ start: 11, end: 17, insert: "forty-five" }] };

test("unknown fields are stripped", () => {
  expect(RunEvent.parse({ type: "answer.delta", text: "hi", extra: 1 })).toEqual({ type: "answer.delta", text: "hi" });
});
test("EditOp rejects overlapping or unsorted ops", () => {
  const base = { id: "e1", runId: "r1", kind: "replaceText", pid: "p", baseHash: "0".repeat(16), ordinalHint: 0, risk: "low" };
  expect(EditOp.safeParse({ ...base, ops: [{ start: 0, end: 5, insert: "a" }, { start: 4, end: 6, insert: "b" }] }).success).toBe(false);
  expect(EditOp.safeParse({ ...base, ops: [{ start: 6, end: 7, insert: "" }, { start: 0, end: 1, insert: "" }] }).success).toBe(false);
  expect(EditOp.safeParse({ ...base, ops: [{ start: 0, end: 1, insert: "" }, { start: 1, end: 2, insert: "x" }] }).success).toBe(true);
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
test("the pane tool protocol is gone: no tool.call event and no mode on run.started", () => {
  const toolCall = { type: "tool.call", callId: "c1", name: "get_outline", args: {}, timeoutMs: 20_000 };
  expect(RunEvent.safeParse(toolCall).success).toBe(false);
  expect(RunEvent.parse({ type: "run.started", runId: "r", mode: "ask", provider: "mock" })).toEqual({
    type: "run.started",
    runId: "r",
    provider: "mock",
  });
});

test("AnswerRequest needs exactly one of optionId, text or skipped", () => {
  expect(AnswerRequest.safeParse({ questionId: "q1", optionId: "a" }).success).toBe(true);
  expect(AnswerRequest.safeParse({ questionId: "q1", text: "Use the 2026 bank" }).success).toBe(true);
  expect(AnswerRequest.safeParse({ questionId: "q1", skipped: true }).success).toBe(true);
  expect(AnswerRequest.safeParse({ questionId: "q1" }).success).toBe(false);
  expect(AnswerRequest.safeParse({ questionId: "q1", optionId: "a", text: "b" }).success).toBe(false);
  expect(AnswerRequest.safeParse({ questionId: "q1", optionId: "a", skipped: true }).success).toBe(false);
  expect(AnswerRequest.safeParse({ questionId: "q1", skipped: false }).success).toBe(false);
});
test("a question's index can't exceed its total", () => {
  const q = { type: "question", questionId: "q1", prompt: "Which?", options: [], allowFreeText: true };
  expect(RunEvent.safeParse({ ...q, index: 2, total: 2 }).success).toBe(true);
  expect(RunEvent.safeParse({ ...q, index: 3, total: 2 }).success).toBe(false);
});
test("snippet marks must be sorted, disjoint, non-empty and inside the text", () => {
  expect(LibrarySnippet.safeParse({ text: "Net 45 days", marks: [[0, 3], [4, 6]] }).success).toBe(true);
  expect(LibrarySnippet.safeParse({ text: "Net 45", marks: [[4, 6], [0, 3]] }).success).toBe(false);
  expect(LibrarySnippet.safeParse({ text: "Net 45", marks: [[0, 4], [3, 6]] }).success).toBe(false);
  expect(LibrarySnippet.safeParse({ text: "Net 45", marks: [[4, 9]] }).success).toBe(false);
  expect(LibrarySnippet.safeParse({ text: "Net 45", marks: [[2, 2]] }).success).toBe(false);
});
test("a Library document's id and matter are 1 to 100 characters, as a question option's id is", () => {
  const doc = { id: "ts-v3", title: "Term Sheet v3", fileName: "Term Sheet v3.docx", type: "termSheet" };
  expect(LibraryDocSummary.safeParse({ ...doc, id: "x".repeat(100), matter: "m".repeat(100) }).success).toBe(true);
  expect(LibraryDocSummary.safeParse({ ...doc, id: "" }).success).toBe(false);
  expect(LibraryDocSummary.safeParse({ ...doc, id: "x".repeat(101) }).success).toBe(false);
  expect(LibraryDocSummary.safeParse({ ...doc, matter: "" }).success).toBe(false);
  expect(LibraryDocSummary.safeParse({ ...doc, matter: "m".repeat(101) }).success).toBe(false);
});
test("a Library document's date is YYYY-MM-DD", () => {
  const doc = { id: "ts-v3", title: "Term Sheet v3", fileName: "Term Sheet v3.docx", type: "termSheet" };
  expect(LibraryDocSummary.safeParse({ ...doc, matter: "northwind", date: "2026-03-14" }).success).toBe(true);
  expect(LibraryDocSummary.safeParse({ ...doc, date: "14/03/2026" }).success).toBe(false);
});
test("a run may name a matter", () => {
  const req = { prompt: "Conform this", snapshot: { kind: "word", paragraphs: [paragraph], selectedPids: [] }, host };
  expect(StartRunRequest.parse({ ...req, matterId: "northwind" }).matterId).toBe("northwind");
  expect(StartRunRequest.safeParse({ ...req, matterId: "" }).success).toBe(false);
});
test("an agent need may name a document type and a question", () => {
  const need = { kind: "source", label: "A term sheet", required: true, docType: "termSheet",
    question: "Which term sheet should I use?" };
  const agent = { id: "term-sheet-conformer", name: "Term sheet conformer", category: "Drafting", description: "d",
    about: "a", hosts: ["word"], produces: ["suggestions"], needs: [need], starterPrompt: "s", instructions: [] };
  expect(AgentInfo.parse(agent).needs[0]).toEqual(need);
  expect(AgentInfo.safeParse({ ...agent, needs: [{ ...need, docType: "memo" }] }).success).toBe(false);
});

const insertSuggestion = () => ({
  ...ok,
  kind: "insertParagraph",
  ops: [],
  paragraph: { position: "after", text: "Late payments bear interest at 1% a month." },
});
const deleteSuggestion = () => ({ ...ok, kind: "deleteParagraph", ops: [] });

test("an insertParagraph suggestion needs paragraph text and no ops", () => {
  expect(Suggestion.safeParse(insertSuggestion()).success).toBe(true);
  expect(Suggestion.safeParse({ ...insertSuggestion(), paragraph: undefined }).success).toBe(false);
  expect(Suggestion.safeParse({ ...insertSuggestion(), ops: [{ start: 0, end: 1, insert: "x" }] }).success).toBe(false);
  expect(Suggestion.safeParse({ ...insertSuggestion(), paragraph: { position: "after", text: "" } }).success).toBe(false);
  expect(Suggestion.safeParse({ ...insertSuggestion(), paragraph: { position: "below", text: "x" } }).success).toBe(false);
});
test("a deleteParagraph suggestion has no ops and no paragraph", () => {
  expect(Suggestion.safeParse(deleteSuggestion()).success).toBe(true);
  expect(Suggestion.safeParse({ ...deleteSuggestion(), ops: ok.ops }).success).toBe(false);
  expect(Suggestion.safeParse({ ...deleteSuggestion(), paragraph: insertSuggestion().paragraph }).success).toBe(false);
});
test("an edit can't carry paragraph text", () => {
  const { paragraph } = insertSuggestion();
  expect(Suggestion.safeParse({ ...ok, paragraph }).success).toBe(false);
  expect(Suggestion.safeParse({ ...ok, kind: "flag", ops: [], paragraph }).success).toBe(false);
});
test("a paragraph suggestion's quote is still an excerpt of baseText", () => {
  expect(Suggestion.safeParse({ ...insertSuggestion(), quote: "sixty" }).success).toBe(false);
  expect(Suggestion.safeParse({ ...deleteSuggestion(), quote: "sixty" }).success).toBe(false);
});

const record = {
  kind: "text",
  suggestionId: "r-s1",
  pid: "p1",
  fingerprints: [{ type: "Deleted", text: "thirty (30)" }, { type: "Added", text: "forty-five" }],
  commentIds: [],
  preText: paragraph.text,
  postText: "Pay within forty-five days.",
  keyCounts: { "Deleted:thirty (30)": 1, "Added:forty-five": 1 },
};

test("an applied record names its kind", () => {
  for (const kind of ["text", "insertParagraph", "deleteParagraph"]) {
    expect(AppliedRecord.safeParse({ ...record, kind }).success).toBe(true);
  }
  expect(AppliedRecord.safeParse({ ...record, kind: undefined }).success).toBe(false);
  expect(AppliedRecord.safeParse({ ...record, kind: "comment" }).success).toBe(false);
  expect(AppliedRecord.safeParse({ ...record, fingerprints: [{ type: "Moved", text: "x" }] }).success).toBe(false);
});
test("a saved suggestion is never applying", () => {
  expect(ThreadSuggestion.safeParse({ suggestion: ok, status: "applying" }).success).toBe(false);
  expect(ThreadSuggestion.safeParse({ suggestion: ok, status: "pending" }).success).toBe(true);
  expect(SuggestionStatusUpdate.safeParse({ status: "applying" }).success).toBe(false);
  expect(SuggestionStatusUpdate.parse({ status: "applied", verified: true, record, appliedOps: ok.ops })).toEqual({
    status: "applied",
    verified: true,
    record,
    appliedOps: ok.ops,
  });
  expect(SuggestionStatusUpdate.safeParse({ status: "failed", messageKey: "" }).success).toBe(false);
});

const THREAD_ID = "0b6f3c1e-5f2a-4c8d-9e7b-1a2b3c4d5e6f";
const savedThread = {
  id: THREAD_ID,
  docKey: "doc-1",
  title: "Term sheet conformer",
  matterId: "northwind",
  createdAt: "2026-12-06T10:00:00.000Z",
  updatedAt: "2026-12-06T10:01:00.000Z",
  runs: [
    {
      runId: "r",
      startedAt: "2026-12-06T10:00:00.000Z",
      prompt: "Conform this to the term sheet",
      agentId: "term-sheet-conformer",
      matterId: "northwind",
      sources: [{ id: "ts-v3", title: "Term Sheet v3", fileName: "Term Sheet v3.docx", type: "termSheet" }],
      status: "completed",
      steps: [{ stepId: "s1", kind: "tool", label: "Reading the term sheet", status: "done" }],
      answer: "One change.",
      citations: [{ citationId: "c1", pid: "p1", quote: "thirty (30)", ordinal: 0 }],
      questions: [
        {
          questionId: "q1",
          index: 1,
          total: 1,
          prompt: "Which term sheet?",
          options: [{ id: "ts-v3", label: "Term Sheet v3" }],
          allowFreeText: false,
          answer: { optionId: "ts-v3" },
        },
      ],
      suggestions: [{ suggestion: ok, status: "applied", verified: true, record, appliedOps: ok.ops }],
    },
  ],
};

test("a saved thread keeps its runs, questions and applied records", () => {
  expect(Thread.parse(savedThread)).toEqual(savedThread);
  const failed = { ...savedThread.runs[0], status: "failed",
    error: { code: "thread_not_found", message: "Thread not found", correlationId: "x" } };
  expect(Thread.safeParse({ ...savedThread, runs: [failed] }).success).toBe(true);
  expect(Thread.safeParse({ ...savedThread, title: "" }).success).toBe(false);
  expect(Thread.safeParse({ ...savedThread, title: "t".repeat(121) }).success).toBe(false);
  expect(Thread.safeParse({ ...savedThread, createdAt: "yesterday" }).success).toBe(false);
});
test("a thread lists as a summary of its runs", () => {
  const summary = { id: THREAD_ID, title: "Term sheet conformer", createdAt: savedThread.createdAt,
    updatedAt: savedThread.updatedAt, runs: [{ runId: "r", agentId: "term-sheet-conformer",
      startedAt: "2026-12-06T10:00:00.000Z", status: "completed" }] };
  expect(ThreadsResponse.parse({ threads: [summary] })).toEqual({ threads: [summary] });
  expect(ThreadsResponse.safeParse({ threads: [{ ...summary, id: "t1" }] }).success).toBe(false);
});
test("a thread id is a UUID", () => {
  expect(Thread.safeParse({ ...savedThread, id: "not-a-uuid" }).success).toBe(false);
  const req = { prompt: "Conform this", snapshot: { kind: "word", paragraphs: [paragraph], selectedPids: [] }, host };
  expect(StartRunRequest.parse({ ...req, threadId: THREAD_ID, docKey: "doc-1" })).toMatchObject({
    threadId: THREAD_ID,
    docKey: "doc-1",
  });
  expect(StartRunRequest.safeParse({ ...req, threadId: "not-a-uuid" }).success).toBe(false);
  expect(StartRunRequest.safeParse({ ...req, docKey: "" }).success).toBe(false);
  expect(StartRunRequest.safeParse({ ...req, docKey: "k".repeat(201) }).success).toBe(false);
});
test("CreateRunResponse carries the thread id", () => {
  expect(CreateRunResponse.parse({ runId: "r", threadId: THREAD_ID })).toEqual({ runId: "r", threadId: THREAD_ID });
  // The pane sends it back as StartRunRequest.threadId, so it is a UUID too.
  expect(CreateRunResponse.safeParse({ runId: "r", threadId: "t1" }).success).toBe(false);
  // Optional: the pane treats a missing one as "no thread yet".
  expect(CreateRunResponse.parse({ runId: "r" })).toEqual({ runId: "r" });
});
test("a missing thread has its own error code", () => {
  const error = { code: "thread_not_found", message: "Thread not found", correlationId: "x" };
  expect(ApiError.safeParse(error).success).toBe(true);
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
