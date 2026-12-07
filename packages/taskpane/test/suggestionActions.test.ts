import { CounselError, type ApplyResult, type HighlightTarget, type RejectReport } from "@counsel/office-gateway";
import type { Suggestion } from "@counsel/shared";
import { afterEach, describe, expect, it, vi } from "vitest";
import { copyText } from "../src/platform/clipboard";
import { hasString } from "../src/strings/t";
import { highlightModeFor, type HighlightMode } from "../src/thread/highlightPolicy";
import { createSuggestionActions, type SuggestionActions } from "../src/thread/suggestionActions";
import { canStartNewThread } from "../src/thread/threadStore";
import {
  completed,
  conformer,
  deferred,
  insertSuggestion,
  lateInterestDelete,
  liabilitySuggestion,
  noticesInsert,
  paymentSuggestion,
  renewalFlag,
  settle,
  setupThread,
  suggestionEvent,
} from "./threadHarness";

const PAYMENT = "Customer shall pay each invoice within thirty (30) days of receipt.";
const PAYMENT_NET_45 = "Customer shall pay each invoice within forty-five (45) days of receipt.";

/** Longer than the highlight debounce (150 ms). */
const flushDebounce = () => new Promise<void>((resolve) => setTimeout(resolve, 200));

let created: SuggestionActions[] = [];

afterEach(() => {
  for (const actions of created) actions.dispose();
  created = [];
  vi.restoreAllMocks();
});

/**
 * A thread whose one run (the conformer's) streamed `suggestions` and completed, with actions over it. The actions
 * exist before the run completes, as in the pane.
 */
async function setup(
  opts: { suggestions?: Suggestion[]; highlightMode?: HighlightMode; complete?: boolean } = {},
) {
  const ctx = setupThread();
  const { store, document: fake, host } = ctx;
  const copySpy = vi.fn((text: string) => Promise.resolve(void text));
  const editorApplySpy = vi.spyOn(fake, "apply");
  const highlightSpy = vi.spyOn(fake, "highlight");
  const clearSpy = vi.spyOn(fake, "clearHighlights");
  const actions = createSuggestionActions({
    store,
    host,
    copyText: copySpy,
    ...(opts.highlightMode === undefined ? {} : { highlightMode: opts.highlightMode }),
  });
  created.push(actions);

  const done = store.getState().send({ prompt: "Conform", agent: conformer });
  await settle();
  const suggestions = opts.suggestions ?? [paymentSuggestion, renewalFlag, liabilitySuggestion];
  ctx.feed().push(...suggestions.map((s, i): [number, ReturnType<typeof suggestionEvent>] => [i + 1, suggestionEvent(s)]));
  if (opts.complete !== false) {
    ctx.feed().push([suggestions.length + 1, completed]);
    await done;
  } else {
    await settle();
  }

  const id = ctx.run().localId;
  const item = (suggestionId: string) => {
    const found = ctx.run().suggestions.find((s) => s.suggestion.id === suggestionId);
    if (found === undefined) throw new Error(`No suggestion ${suggestionId}`);
    return found;
  };
  return {
    ...ctx,
    fake,
    actions,
    id,
    copySpy,
    editorApplySpy,
    highlightSpy,
    clearSpy,
    item,
    status: (suggestionId: string) => item(suggestionId).status,
    statuses: () => ctx.run().suggestions.map((s) => s.status),
    lastHighlightedPids: () => (highlightSpy.mock.calls.at(-1)?.[0] ?? []).map((t: HighlightTarget) => t.pid),
  };
}

describe("suggestion actions", () => {
  it("discard then undo returns to pending", async () => {
    const { actions, id, status } = await setup();

    actions.discard(id, "r-s1");
    expect(status("r-s1")).toBe("discarded");

    actions.undoDiscard(id, "r-s1");
    expect(status("r-s1")).toBe("pending");
  });

  it("discard works on a conflict; undo only on a discarded suggestion", async () => {
    const { actions, id, status, store } = await setup();
    store.getState().patchSuggestion(id, "r-s1", { status: "conflict" });
    store.getState().patchSuggestion(id, "r-s3", { status: "applied" });

    actions.discard(id, "r-s1");
    actions.discard(id, "r-s3");
    actions.undoDiscard(id, "r-s2");

    expect(status("r-s1")).toBe("discarded");
    expect(status("r-s3")).toBe("applied");
    expect(status("r-s2")).toBe("pending");
  });

  it("applyAll applies pending edits and flags and skips discarded ones", async () => {
    const { actions, id, statuses, fake } = await setup();

    actions.discard(id, "r-s2");
    await actions.applyAll(id);

    expect(statuses()).toEqual(["applied", "discarded", "applied"]);
    expect(fake.paragraphText("nw-payment")).toContain("forty-five (45)");
    expect(fake.paragraphText("nw-liability")).toContain("twelve (12)");
    expect(fake.comments("nw-renewal")).toEqual([]);
  });

  it("applyAll sends every pending suggestion in document order", async () => {
    const { actions, id, editorApplySpy, item } = await setup({
      suggestions: [liabilitySuggestion, paymentSuggestion, renewalFlag],
    });

    await actions.applyAll(id);

    expect(editorApplySpy).toHaveBeenCalledTimes(1);
    // The renewal clause (4.2) comes before payment (5.2) and liability (9.1).
    expect(editorApplySpy.mock.calls[0]?.[0].map((t) => t.suggestionId)).toEqual(["r-s2", "r-s1", "r-s3"]);
    expect(item("r-s1")).toMatchObject({ status: "applied", verified: true });
    expect(item("r-s1").record?.pid).toBe("nw-payment");
    expect(item("r-s1").appliedOps).toEqual(paymentSuggestion.ops);
  });

  it("ignores apply for suggestions already applying", async () => {
    const { actions, id, editorApplySpy, statuses, fake } = await setup();

    const first = actions.applyAll(id);
    expect(statuses()).toEqual(["applying", "applying", "applying"]);
    const second = actions.applyAll(id);
    const third = actions.apply(id, ["r-s1"]);
    await Promise.all([first, second, third]);

    expect(editorApplySpy).toHaveBeenCalledTimes(1);
    expect(statuses()).toEqual(["applied", "applied", "applied"]);
    expect(fake.trackedChanges("nw-payment")).toHaveLength(4);
  });

  it("apply ignores suggestions that are applied, discarded or unknown", async () => {
    const { actions, id, editorApplySpy } = await setup();
    await actions.apply(id, ["r-s1"]);
    actions.discard(id, "r-s2");
    editorApplySpy.mockClear();

    await actions.apply(id, ["r-s1", "r-s2", "nope"]);
    await actions.apply("no-such-run", ["r-s3"]);

    expect(editorApplySpy).not.toHaveBeenCalled();
  });

  it("a lawyer edit elsewhere in the paragraph is rebased and applied", async () => {
    const { actions, id, status, fake } = await setup();
    fake.replaceText("nw-payment", "Customer must pay each invoice within thirty (30) days of receipt.");

    await actions.apply(id, ["r-s1"]);

    expect(status("r-s1")).toBe("applied");
    expect(fake.paragraphText("nw-payment")).toBe(
      "Customer must pay each invoice within forty-five (45) days of receipt.",
    );
  });

  it("an overlapping lawyer edit is a conflict; reanchor applies to the current text", async () => {
    const { actions, id, status, fake, editorApplySpy } = await setup();
    // Touches the op.
    fake.replaceText("nw-payment", "Customer shall pay each invoice within  thirty (30) days of receipt.");

    await actions.apply(id, ["r-s1"]);
    expect(status("r-s1")).toBe("conflict");
    expect(fake.paragraphText("nw-payment")).toBe(
      "Customer shall pay each invoice within  thirty (30) days of receipt.",
    );
    expect(editorApplySpy.mock.calls[0]?.[0][0]).toMatchObject({ kind: "edit", mode: "rebase" });

    await actions.apply(id, ["r-s1"], { reanchor: true });
    expect(status("r-s1")).toBe("applied");
    expect(editorApplySpy.mock.calls[1]?.[0][0]).toMatchObject({ kind: "edit", mode: "reanchor" });
    expect(fake.paragraphText("nw-payment")).toBe(
      "Customer shall pay each invoice within  forty-five (45) days of receipt.",
    );
  });

  it("edits carry the Counsel comment only with withComment; flags always do; it ends with any source quote", async () => {
    const noRationale = { ...liabilitySuggestion, rationale: undefined };
    const sourced = {
      ...paymentSuggestion,
      sourceQuote: { docId: "ts-v3", title: "Term Sheet v3", quote: "Payment: Net 45 from invoice." },
    };
    const { actions, id, fake } = await setup({ suggestions: [sourced, renewalFlag, noRationale] });

    await actions.apply(id, ["r-s1"], { withComment: true });
    await actions.apply(id, ["r-s2"]);
    await actions.apply(id, ["r-s3"]);

    expect(fake.comments("nw-payment").map((c) => c.text)).toEqual([
      "Counsel: Term Sheet v3 sets payment at Net 45.\nSource (Term Sheet v3): “Payment: Net 45 from invoice.”",
    ]);
    expect(fake.comments("nw-renewal").map((c) => c.text)).toEqual([
      "Counsel: Term Sheet v3 doesn't address renewal.",
    ]);
    expect(fake.comments("nw-liability")).toEqual([]);

    const flagWithoutRationale = { ...renewalFlag, id: "r-s4", rationale: undefined };
    const other = await setup({ suggestions: [flagWithoutRationale] });
    await other.actions.apply(other.id, ["r-s4"]);
    expect(other.fake.comments("nw-renewal").map((c) => c.text)).toEqual([
      "Counsel: Renewal isn't in the term sheet",
    ]);
  });

  it("failed and blocked results carry their message keys", async () => {
    const { actions, id, item, editorApplySpy } = await setup();
    editorApplySpy.mockResolvedValueOnce([
      { suggestionId: "r-s1", status: "failed", reason: "not_placed" },
      { suggestionId: "r-s2", status: "blocked", reason: "locked" },
      { suggestionId: "r-s3", status: "blocked", reason: "read_only" },
    ] satisfies ApplyResult[]);

    await actions.applyAll(id);

    expect(item("r-s1")).toMatchObject({ status: "failed", messageKey: "suggestion.failed.not_placed" });
    expect(item("r-s2")).toMatchObject({ status: "blocked", messageKey: "suggestion.blocked.locked" });
    expect(item("r-s3")).toMatchObject({ status: "blocked", messageKey: "suggestion.blocked.read_only" });
  });

  it("a missing result or a throwing editor fails the items with office_error, never leaving them applying", async () => {
    const { actions, id, item, editorApplySpy } = await setup();
    editorApplySpy.mockResolvedValueOnce([{ suggestionId: "r-s1", status: "conflict" }]);
    await actions.apply(id, ["r-s1", "r-s2"]);
    expect(item("r-s1").status).toBe("conflict");
    expect(item("r-s2")).toMatchObject({ status: "failed", messageKey: "suggestion.failed.office_error" });

    editorApplySpy.mockRejectedValueOnce(new Error("GeneralException"));
    await actions.apply(id, ["r-s1", "r-s3"]);
    expect(item("r-s1")).toMatchObject({ status: "failed", messageKey: "suggestion.failed.office_error" });
    expect(item("r-s3")).toMatchObject({ status: "failed", messageKey: "suggestion.failed.office_error" });
  });

  it("rejectRun marks applied items rejected and keeps others", async () => {
    const { actions, id, statuses, fake, run } = await setup();
    actions.discard(id, "r-s2");
    await actions.applyAll(id);
    expect(fake.paragraphText("nw-payment")).toBe(PAYMENT_NET_45);

    await actions.rejectRun(id);

    expect(statuses()).toEqual(["rejected", "discarded", "rejected"]);
    expect(fake.paragraphText("nw-payment")).toBe(PAYMENT);
    expect(fake.trackedChanges("nw-payment")).toEqual([]);
    expect(run().rejectNotice).toBeUndefined();
  });

  it("rejectRun: unverified items are rejected with a notice; left-alone items stay applied", async () => {
    const { actions, id, item, fake, run } = await setup();
    await actions.applyAll(id);
    const rejectSpy = vi.spyOn(fake, "rejectRun").mockResolvedValueOnce({
      restored: ["r-s1"],
      unverified: ["r-s2"],
      leftAlone: ["r-s3"],
      commentsKept: ["r-s2"],
    } satisfies RejectReport);

    await actions.rejectRun(id);

    expect(rejectSpy.mock.calls[0]?.[0].map((r) => r.suggestionId)).toEqual(["r-s1", "r-s2", "r-s3"]);
    expect(item("r-s1")).toMatchObject({ status: "rejected", messageKey: undefined });
    expect(item("r-s2")).toMatchObject({ status: "rejected", messageKey: "suggestion.rejectUnverified" });
    expect(item("r-s3").status).toBe("applied");
    expect(run().rejectNotice).toEqual({ leftAlone: 1, unverified: 1, commentsKept: 1 });
  });

  it("a rejectRun that Word fails leaves the items and sets the run's action error until an action succeeds", async () => {
    const { actions, id, statuses, fake, run } = await setup();
    await actions.applyAll(id);
    vi.spyOn(fake, "rejectRun").mockRejectedValueOnce(
      new CounselError({ kind: "office", userMessageKey: "office.generic", officeCode: "GeneralException" }),
    );

    await actions.rejectRun(id);
    expect(statuses()).toEqual(["applied", "applied", "applied"]);
    expect(run().actionError).toEqual({ key: "suggestions.rejectFailed" });
    expect(hasString("suggestions.rejectFailed")).toBe(true);

    await actions.rejectRun(id);
    expect(statuses()).toEqual(["rejected", "rejected", "rejected"]);
    expect(run().actionError).toBeUndefined();
  });

  it("rejectRun is ignored while a reject for the run is in flight, and with nothing applied", async () => {
    const { actions, id, fake } = await setup();
    const rejectSpy = vi.spyOn(fake, "rejectRun");
    await actions.rejectRun(id);
    expect(rejectSpy).not.toHaveBeenCalled();

    await actions.applyAll(id);
    await Promise.all([actions.rejectRun(id), actions.rejectRun(id)]);
    expect(rejectSpy).toHaveBeenCalledTimes(1);
  });

  it("marks the thread busy while an apply or a reject is in flight, so New thread waits", async () => {
    const { actions, id, store, fake } = await setup();
    const busy = () => store.getState().actionsBusy;
    expect(busy()).toBe(false);

    const applying = actions.apply(id, ["r-s1"]);
    expect(busy()).toBe(true);
    expect(canStartNewThread(store.getState())).toBe(false);
    await applying;
    expect(busy()).toBe(false);

    // A reject has nothing `applying` to show for it: only the busy flag keeps New thread from losing its records.
    const report = deferred<RejectReport>();
    vi.spyOn(fake, "rejectRun").mockReturnValueOnce(report.promise);
    const rejecting = actions.rejectRun(id);
    expect(busy()).toBe(true);
    store.getState().newThread();
    expect(store.getState().runs).toHaveLength(1);
    report.resolve({ restored: ["r-s1"], leftAlone: [], unverified: [], commentsKept: [] });
    await rejecting;
    expect(busy()).toBe(false);

    // A reject that Word fails ends the busy spell too.
    await actions.apply(id, ["r-s3"]);
    vi.spyOn(fake, "rejectRun").mockRejectedValueOnce(new Error("GeneralException"));
    await actions.rejectRun(id);
    expect(busy()).toBe(false);
    expect(canStartNewThread(store.getState())).toBe(true);
  });

  it("show selects the quote, or the inserted text of an applied edit", async () => {
    const { actions, id, fake } = await setup();

    await actions.show(id, "r-s1");
    expect(fake.lastSelected).toEqual({ pid: "nw-payment", quote: "thirty (30)" });

    await actions.apply(id, ["r-s1", "r-s2"]);
    await actions.show(id, "r-s1");
    expect(fake.lastSelected).toEqual({ pid: "nw-payment", quote: "forty-five" });

    await actions.show(id, "r-s2");
    expect(fake.lastSelected).toEqual({ pid: "nw-renewal", quote: renewalFlag.quote });
  });

  it("show says when the target's text changed or its paragraph is gone", async () => {
    const { actions, id, fake } = await setup();
    expect(await actions.show(id, "r-s1")).toBe("selected");

    fake.replaceText("nw-payment", "Customer shall pay each invoice within sixty (60) days of receipt.");
    expect(await actions.show(id, "r-s1")).toBe("textChanged");
    fake.deleteParagraph("nw-renewal");
    expect(await actions.show(id, "r-s2")).toBe("missing");
  });

  it("copy puts the changed paragraph on the clipboard", async () => {
    const { actions, id, copySpy } = await setup();

    await actions.copy(id, "r-s1");
    expect(copySpy).toHaveBeenCalledWith(PAYMENT_NET_45);

    await actions.copy(id, "r-s2");
    expect(copySpy).toHaveBeenLastCalledWith("Term Sheet v3 doesn't address renewal.");
  });
});

describe("paragraph suggestions", () => {
  const NOTICES = noticesInsert.paragraph?.text ?? "";
  const ENTIRE_AGREEMENT = noticesInsert.baseText;
  const LATE_INTEREST = lateInterestDelete.baseText;

  it("apply sends an insertParagraph target with its ordinal", async () => {
    const { actions, id, editorApplySpy, item, fake } = await setup({ suggestions: [noticesInsert] });

    await actions.apply(id, ["p-s1"], { withComment: true });

    expect(editorApplySpy.mock.calls[0]?.[0]).toEqual([
      {
        kind: "insertParagraph",
        suggestionId: "p-s1",
        pid: "nw-30",
        baseText: ENTIRE_AGREEMENT,
        ordinal: 29,
        position: "after",
        text: NOTICES,
        comment: "Counsel: Section 10 has no notices clause, which a supply agreement usually has.",
      },
    ]);
    expect(item("p-s1")).toMatchObject({ status: "applied", verified: true });
    const inserted = item("p-s1").record?.pid ?? "";
    expect(inserted).not.toBe("nw-30");
    expect(fake.paragraphText(inserted)).toBe(NOTICES);
    expect(fake.comments(inserted)).toHaveLength(1);
  });

  it("apply sends a deleteParagraph target", async () => {
    const { actions, id, editorApplySpy, statuses, fake } = await setup({
      suggestions: [lateInterestDelete, paymentSuggestion, renewalFlag],
    });

    await actions.applyAll(id);

    const targets = editorApplySpy.mock.calls[0]?.[0] ?? [];
    // Every target carries its suggestion's ordinal, so the editor can find a paragraph again by its text.
    expect(targets.map((t) => [t.suggestionId, t.ordinal])).toEqual([
      ["r-s2", 13],
      ["r-s1", 16],
      ["p-s2", 17],
    ]);
    expect(targets[2]).toEqual({
      kind: "deleteParagraph",
      suggestionId: "p-s2",
      pid: "nw-18",
      baseText: LATE_INTEREST,
      ordinal: 17,
    });
    expect(statuses()).toEqual(["applied", "applied", "applied"]);
    expect(fake.paragraphText("nw-18")).toBe("");
    expect(fake.comments("nw-18")).toEqual([]);
  });

  it("show selects the inserted paragraph once applied", async () => {
    const long = insertSuggestion({
      id: "p-s3",
      pid: "nw-13",
      title: "Add a renewal notice",
      text: "Supplier shall remind Customer of each renewal in writing. ".repeat(6).trim(),
    });
    const { actions, id, fake, item } = await setup({ suggestions: [noticesInsert, lateInterestDelete, long] });

    await actions.show(id, "p-s1");
    expect(fake.lastSelected).toEqual({ pid: "nw-30", quote: noticesInsert.quote });
    await actions.show(id, "p-s2");
    expect(fake.lastSelected).toEqual({ pid: "nw-18", quote: lateInterestDelete.quote });

    await actions.applyAll(id);
    expect(await actions.show(id, "p-s1")).toBe("selected");
    expect(fake.lastSelected).toEqual({ pid: item("p-s1").record?.pid, quote: NOTICES });
    // Word searches at most 255 characters.
    await actions.show(id, "p-s3");
    expect(fake.lastSelected).toEqual({ pid: item("p-s3").record?.pid, quote: long.paragraph?.text.slice(0, 255) });
    // A deleted paragraph is shown whole.
    expect(await actions.show(id, "p-s2")).toBe("selected");
    expect(fake.lastSelected).toEqual({ pid: "nw-18", quote: null });
  });

  it("show finds an applied suggestion where it was written, after the paragraph ids changed", async () => {
    const { actions, id, fake, item } = await setup({ suggestions: [paymentSuggestion] });
    fake.renumber();

    await actions.apply(id, ["r-s1"]);
    const written = item("r-s1").record?.pid;
    expect(written).not.toBe("nw-payment");

    expect(await actions.show(id, "r-s1")).toBe("selected");
    expect(fake.lastSelected).toEqual({ pid: written, quote: "forty-five" });
  });

  it("show finds each suggestion's paragraph by its text after the ids changed, applied or not", async () => {
    const { actions, id, fake, item } = await setup({
      suggestions: [paymentSuggestion, lateInterestDelete, noticesInsert],
    });
    fake.renumber();
    expect(await actions.show(id, "r-s1")).toBe("selected");
    expect(fake.lastSelected).toEqual({ pid: "nw-payment~r1", quote: "thirty (30)" });
    expect(await actions.show(id, "p-s2")).toBe("selected");
    expect(fake.lastSelected).toEqual({ pid: "nw-18~r1", quote: lateInterestDelete.quote });

    await actions.applyAll(id);
    const inserted = item("p-s1").record?.pid ?? "";
    fake.renumber();

    expect(await actions.show(id, "r-s1")).toBe("selected");
    expect(fake.lastSelected).toEqual({ pid: "nw-payment~r1~r2", quote: "forty-five" });
    expect(await actions.show(id, "p-s1")).toBe("selected");
    expect(fake.lastSelected).toEqual({ pid: `${inserted}~r2`, quote: NOTICES });
    // The deleted paragraph reads "": it is found by its deleted text, and shown whole.
    expect(await actions.show(id, "p-s2")).toBe("selected");
    expect(fake.lastSelected).toEqual({ pid: "nw-18~r1~r2", quote: null });
  });

  it("Reject this run finds a paragraph Counsel deleted after the ids changed, near its suggestion's ordinal", async () => {
    const { actions, id, fake, status } = await setup({ suggestions: [lateInterestDelete, paymentSuggestion] });
    await actions.applyAll(id);
    fake.renumber();
    const rejectSpy = vi.spyOn(fake, "rejectRun");

    await actions.rejectRun(id);

    expect(rejectSpy.mock.calls[0]?.[0].map((r) => [r.suggestionId, r.ordinal])).toEqual([
      ["p-s2", 17],
      ["r-s1", 16],
    ]);
    expect([status("p-s2"), status("r-s1")]).toEqual(["rejected", "rejected"]);
    expect(fake.paragraphText("nw-18~r1")).toBe(LATE_INTEREST);
    expect(fake.trackedChanges("nw-18~r1")).toEqual([]);
  });

  it("copy copies the new paragraph's text, or the deleted paragraph's", async () => {
    const { actions, id, copySpy } = await setup({ suggestions: [noticesInsert, lateInterestDelete] });

    await actions.copy(id, "p-s1");
    expect(copySpy).toHaveBeenLastCalledWith(NOTICES);

    await actions.copy(id, "p-s2");
    expect(copySpy).toHaveBeenLastCalledWith(LATE_INTEREST);
  });

  it("pending paragraph suggestions are highlighted by their quote", async () => {
    const ctx = await setup({ suggestions: [paymentSuggestion, lateInterestDelete, noticesInsert] });
    await flushDebounce();

    expect(ctx.highlightSpy.mock.calls.at(-1)?.[0]).toEqual([
      { pid: "nw-payment", baseText: PAYMENT, ordinal: 16, ops: paymentSuggestion.ops, quote: "thirty (30)" },
      { pid: "nw-18", baseText: LATE_INTEREST, ordinal: 17, ops: [], quote: lateInterestDelete.quote },
      { pid: "nw-30", baseText: ENTIRE_AGREEMENT, ordinal: 29, ops: [], quote: noticesInsert.quote },
    ]);
    expect(ctx.fake.highlights()).toEqual(["thirty", "30", lateInterestDelete.quote, noticesInsert.quote]);
  });
});

describe("highlights", () => {
  it("highlights pending targets after the run completes and after a discard", async () => {
    const ctx = await setup({ complete: false });
    await flushDebounce();
    // Nothing is highlighted while the run streams.
    expect(ctx.highlightSpy).not.toHaveBeenCalled();

    ctx.feed().push([4, completed]);
    await flushDebounce();
    expect(ctx.highlightSpy).toHaveBeenLastCalledWith(
      expect.arrayContaining([expect.objectContaining({ pid: "nw-payment" })]),
    );
    expect(ctx.lastHighlightedPids()).toEqual(["nw-payment", "nw-renewal", "nw-liability"]);
    expect(ctx.fake.highlights()).toEqual(["thirty", "30", renewalFlag.quote, "six", "6"]);

    ctx.actions.discard(ctx.id, "r-s1");
    await flushDebounce();
    expect(ctx.clearSpy).toHaveBeenCalled();
    expect(ctx.lastHighlightedPids()).not.toContain("nw-payment");
    expect(ctx.fake.highlights()).toEqual([renewalFlag.quote, "six", "6"]);
  });

  it("debounces bursts of changes into one refresh", async () => {
    const ctx = await setup();
    await flushDebounce();
    ctx.highlightSpy.mockClear();

    ctx.actions.discard(ctx.id, "r-s1");
    ctx.actions.discard(ctx.id, "r-s2");
    ctx.actions.undoDiscard(ctx.id, "r-s1");
    await flushDebounce();

    expect(ctx.highlightSpy).toHaveBeenCalledTimes(1);
    expect(ctx.lastHighlightedPids()).toEqual(["nw-payment", "nw-liability"]);
  });

  it("never refreshes while an apply is in flight; refreshes after it", async () => {
    const ctx = await setup();
    await flushDebounce();
    ctx.highlightSpy.mockClear();
    ctx.clearSpy.mockClear();
    const applying = deferred<ApplyResult[]>();
    ctx.editorApplySpy.mockImplementationOnce(() => applying.promise);

    const apply = ctx.actions.apply(ctx.id, ["r-s1"]);
    ctx.actions.discard(ctx.id, "r-s2");
    await flushDebounce();
    expect(ctx.clearSpy).not.toHaveBeenCalled();
    expect(ctx.highlightSpy).not.toHaveBeenCalled();

    applying.resolve([{ suggestionId: "r-s1", status: "conflict" }]);
    await apply;
    await flushDebounce();
    expect(ctx.clearSpy).toHaveBeenCalledTimes(1);
    expect(ctx.lastHighlightedPids()).toEqual(["nw-liability"]);
  });

  it("highlight failures never block an action", async () => {
    const ctx = await setup({ complete: false });
    ctx.highlightSpy.mockRejectedValue(new Error("GeneralException"));
    ctx.clearSpy.mockRejectedValue(new Error("GeneralException"));
    ctx.feed().push([4, completed]);
    await flushDebounce();
    expect(ctx.highlightSpy).toHaveBeenCalled();

    ctx.actions.discard(ctx.id, "r-s2");
    await flushDebounce();
    await ctx.actions.applyAll(ctx.id);
    await flushDebounce();

    expect(ctx.statuses()).toEqual(["applied", "discarded", "applied"]);
    expect(ctx.clearSpy).toHaveBeenCalled();
  });

  it("focused mode highlights only the focused pending suggestion", async () => {
    const ctx = await setup({ highlightMode: "focused" });
    await flushDebounce();
    expect(ctx.highlightSpy).not.toHaveBeenCalled();

    ctx.actions.focus(ctx.id, "r-s3");
    await flushDebounce();
    expect(ctx.lastHighlightedPids()).toEqual(["nw-liability"]);

    ctx.actions.focus(ctx.id, "r-s1");
    await flushDebounce();
    expect(ctx.lastHighlightedPids()).toEqual(["nw-payment"]);

    ctx.actions.discard(ctx.id, "r-s1");
    await flushDebounce();
    expect(ctx.fake.highlights()).toEqual([]);
  });

  it("highlightModeFor highlights every pending suggestion until the Word check says otherwise", () => {
    expect(highlightModeFor("Mac")).toBe("all");
    expect(highlightModeFor("OfficeOnline")).toBe("all");
  });
});

describe("copyText", () => {
  const original = Object.getOwnPropertyDescriptor(navigator, "clipboard");
  const originalExec = Object.getOwnPropertyDescriptor(document, "execCommand");

  afterEach(() => {
    if (original) Object.defineProperty(navigator, "clipboard", original);
    else Reflect.deleteProperty(navigator, "clipboard");
    if (originalExec) Object.defineProperty(document, "execCommand", originalExec);
    else Reflect.deleteProperty(document, "execCommand");
  });

  const stubClipboard = (writeText: (text: string) => Promise<void>) =>
    Object.defineProperty(navigator, "clipboard", { value: { writeText }, configurable: true });

  /** Stubs `execCommand`, recording the text selected when it runs. */
  function stubExecCommand(result: boolean) {
    const copied: string[] = [];
    const exec = vi.fn((command: string) => {
      const active = document.activeElement;
      if (command === "copy" && active instanceof HTMLTextAreaElement) {
        copied.push(active.value.slice(active.selectionStart, active.selectionEnd));
      }
      return result;
    });
    Object.defineProperty(document, "execCommand", { value: exec, configurable: true });
    return { exec, copied };
  }

  it("uses the async clipboard", async () => {
    const writeText = vi.fn(() => Promise.resolve());
    stubClipboard(writeText);
    const { exec } = stubExecCommand(true);

    await copyText("Net 45");

    expect(writeText).toHaveBeenCalledWith("Net 45");
    expect(exec).not.toHaveBeenCalled();
  });

  it("falls back to a hidden textarea when the async clipboard fails, and restores focus", async () => {
    stubClipboard(() => Promise.reject(new DOMException("Denied", "NotAllowedError")));
    const { copied } = stubExecCommand(true);
    const button = document.createElement("button");
    document.body.append(button);
    button.focus();

    await copyText("Net 45");

    expect(copied).toEqual(["Net 45"]);
    expect(document.querySelector("textarea")).toBeNull();
    expect(document.activeElement).toBe(button);
    button.remove();
  });

  it("rejects when neither way copies", async () => {
    Reflect.deleteProperty(navigator, "clipboard");
    stubExecCommand(false);

    await expect(copyText("Net 45")).rejects.toThrow();
    expect(document.querySelector("textarea")).toBeNull();
  });
});
