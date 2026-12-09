import type { AppliedRecord } from "@counsel/shared";
import { describe, expect, it } from "vitest";
import { t } from "../src/strings/t";
import { restoreRuns } from "../src/thread/restore";
import {
  conformer,
  liabilitySuggestion,
  noticesInsert,
  ordinalOf,
  paymentSuggestion,
  renewalFlag,
  savedRun,
  savedThread,
  sourceOf,
  termSheetOptions,
  termSheetV3,
} from "./threadHarness";

const paymentRecord: AppliedRecord = {
  kind: "text",
  suggestionId: "r-s1",
  pid: "nw-payment",
  fingerprints: [
    { type: "Deleted", text: "thirty (30)" },
    { type: "Added", text: "forty-five (45)" },
  ],
  commentIds: ["c-1"],
  preText: paymentSuggestion.baseText,
  postText: "Customer shall pay each invoice within forty-five (45) days of receipt.",
  keyCounts: { "Deleted:thirty (30)": 1, "Added:forty-five (45)": 1 },
};

const question = (questionId: string, index: number) => ({
  questionId,
  index,
  total: 2,
  prompt: "Which term sheet should I use?",
  options: termSheetOptions,
  allowFreeText: false,
});

describe("restoreRuns", () => {
  it("restoreRuns marks a running run as interrupted and keeps statuses and records", () => {
    const appliedOps = [{ start: 39, end: 50, insert: "forty-five (45)" }];
    const thread = savedThread([
      savedRun({
        runId: "run-1",
        steps: [{ stepId: "read", kind: "tool", label: "Reading clauses", status: "done" }],
        answer: "Conformed to Term Sheet v3.",
        citations: [
          { citationId: "c1", pid: "nw-payment", quote: "thirty (30)", ordinal: ordinalOf("nw-payment") },
          { citationId: "c2", pid: "nw-gone", quote: "gone" },
        ],
        questions: [
          { ...question("q1", 1), answer: { optionId: "v3" } },
          question("q2", 2),
          // A later round that reused an id: the pane showed the first, as it does live.
          { ...question("q1", 1), answer: { text: "Term Sheet v4" } },
        ],
        suggestions: [
          { suggestion: paymentSuggestion, status: "applied", verified: true, record: paymentRecord, appliedOps },
          { suggestion: renewalFlag, status: "discarded" },
          { suggestion: liabilitySuggestion, status: "failed", messageKey: "suggestion.failed.office_error" },
        ],
      }),
      savedRun({
        runId: "run-2",
        agentId: "retired-agent",
        prompt: "Add a notices clause.",
        sources: [],
        status: "running",
        suggestions: [{ suggestion: noticesInsert, status: "pending" }],
      }),
    ]);

    const [first, second, ...rest] = restoreRuns(thread, [conformer]);

    expect(rest).toEqual([]);
    expect(first).toMatchObject({
      runId: "run-1",
      prompt: conformer.starterPrompt,
      agent: conformer,
      sources: [sourceOf(termSheetV3)],
      status: "completed",
      steps: [{ stepId: "read", kind: "tool", label: "Reading clauses", status: "done" }],
      answer: "Conformed to Term Sheet v3.",
      citations: [
        { citationId: "c1", pid: "nw-payment", quote: "thirty (30)" },
        { citationId: "c2", pid: "nw-gone", quote: "gone" },
      ],
      ordinals: { "nw-payment": ordinalOf("nw-payment") },
    });
    expect(first?.error).toBeUndefined();
    expect(first?.suggestions).toEqual([
      { suggestion: paymentSuggestion, status: "applied", verified: true, record: paymentRecord, appliedOps },
      { suggestion: renewalFlag, status: "discarded" },
      { suggestion: liabilitySuggestion, status: "failed", messageKey: "suggestion.failed.office_error" },
    ]);
    expect(first?.questions).toEqual([
      { ...question("q1", 1), status: "answered", answer: { optionId: "v3" } },
      { ...question("q2", 2), status: "answered", answer: { skipped: true } },
    ]);

    expect(second).toMatchObject({ runId: "run-2", status: "failed", error: { key: "run.interrupted" } });
    expect(second?.agent).toBeUndefined();
    expect(second?.suggestions).toEqual([{ suggestion: noticesInsert, status: "pending" }]);
    expect(t("run.interrupted")).toBe("This run was interrupted. Its saved suggestions are below.");

    // Each restore gives every run a local id of its own.
    const again = restoreRuns(thread, [conformer]);
    const localIds = [first, second, ...again].map((run) => run?.localId);
    expect(new Set(localIds).size).toBe(4);
  });

  it("a saved run's error reads as a live run's would", () => {
    const failed = (code: "provider_error" | "server_error" | "service_stopped") =>
      savedRun({ status: "failed", error: { code, message: "Server-side detail", correlationId: "corr-1" } });
    const thread = savedThread([
      failed("provider_error"),
      failed("server_error"),
      failed("service_stopped"),
      savedRun({ status: "cancelled" }),
    ]);

    const runs = restoreRuns(thread, [conformer]);

    expect(runs.map((run) => [run.status, run.error])).toEqual([
      ["failed", { key: "run.failed.provider_error", correlationId: "corr-1" }],
      ["failed", { key: "run.failed.generic", correlationId: "corr-1" }],
      ["failed", { key: "run.serviceLost", correlationId: "corr-1" }],
      ["cancelled", undefined],
    ]);
  });
});
