import { FluentProvider, webLightTheme } from "@fluentui/react-components";
import type { AppliedRecord } from "@counsel/office-gateway";
import type { Suggestion } from "@counsel/shared";
import { act, cleanup, fireEvent, render, screen, within } from "@testing-library/react";
import { afterEach, describe, expect, test, vi } from "vitest";
import { SuggestionsCard } from "../src/features/suggestions/SuggestionsCard";
import type { SuggestionActions } from "../src/thread/suggestionActions";
import type { SuggestionItem, SuggestionStatus, ThreadRun } from "../src/thread/threadStore";
import { t } from "../src/strings/t";
import {
  deleteSuggestion,
  editSuggestion,
  insertSuggestion,
  lateInterestDelete,
  noticesInsert,
  renewalFlag,
} from "./threadHarness";

const RUN = "local-1";

const edit = (id: string, title = `Edit ${id}`, extra: Partial<Suggestion> = {}): Suggestion => ({
  ...editSuggestion({ id, pid: "nw-payment", title, find: "thirty (30)", replace: "forty-five (45)" }),
  ...extra,
});

const item = (suggestion: Suggestion, status: SuggestionStatus = "pending", extra: Partial<SuggestionItem> = {}) => ({
  suggestion,
  status,
  ...extra,
});

const record = (suggestionId: string, commentIds: string[] = []): AppliedRecord => ({
  kind: "text",
  suggestionId,
  pid: "nw-payment",
  fingerprints: [{ type: "Added", text: "forty-five" }],
  commentIds,
  preText: "",
  postText: "",
  keyCounts: {},
});

const applied = (suggestion: Suggestion, extra: Partial<SuggestionItem> = {}): SuggestionItem =>
  item(suggestion, "applied", { verified: true, record: record(suggestion.id), ...extra });

function mockActions() {
  return {
    discard: vi.fn<SuggestionActions["discard"]>(),
    undoDiscard: vi.fn<SuggestionActions["undoDiscard"]>(),
    apply: vi.fn<SuggestionActions["apply"]>(() => Promise.resolve()),
    applyAll: vi.fn<SuggestionActions["applyAll"]>(() => Promise.resolve()),
    rejectRun: vi.fn<SuggestionActions["rejectRun"]>(() => Promise.resolve()),
    show: vi.fn<SuggestionActions["show"]>(() => Promise.resolve("selected")),
    copy: vi.fn<SuggestionActions["copy"]>(() => Promise.resolve()),
    focus: vi.fn<SuggestionActions["focus"]>(),
    dispose: vi.fn<SuggestionActions["dispose"]>(),
  } satisfies SuggestionActions;
}

const runWith = (suggestions: SuggestionItem[], patch: Partial<ThreadRun> = {}): ThreadRun => ({
  localId: RUN,
  runId: "run-1",
  prompt: "Conform this document.",
  sources: [],
  status: "completed",
  steps: [],
  answer: "",
  citations: [],
  ordinals: {},
  suggestions,
  questions: [],
  warnings: [],
  ...patch,
});

/** The card for a run with `suggestions`; `update` re-renders it with new ones. */
function renderCard(suggestions: SuggestionItem[], patch: Partial<ThreadRun> = {}) {
  const actions = mockActions();
  const ui = (run: ThreadRun) => (
    <FluentProvider theme={webLightTheme}>
      <SuggestionsCard run={run} actions={actions} />
      <button type="button">Elsewhere</button>
    </FluentProvider>
  );
  const view = render(ui(runWith(suggestions, patch)));
  const update = (next: SuggestionItem[], nextPatch: Partial<ThreadRun> = {}) =>
    view.rerender(ui(runWith(next, nextPatch)));
  return { actions, update };
}

const button = (name: string) => screen.getByRole<HTMLButtonElement>("button", { name });
const row = (id: string) => {
  const found = screen.getAllByTestId("suggestion").find((el) => el.getAttribute("data-suggestion-id") === id);
  if (found === undefined) throw new Error(`No row ${id}`);
  return found;
};
const announcer = () => screen.getByTestId("suggestions-announcer");

/** Runs `fn` inside `act`, then lets every pending promise chain settle. */
async function settle(fn: () => void = () => undefined): Promise<void> {
  await act(async () => {
    fn();
    await new Promise<void>((resolve) => setTimeout(resolve, 0));
  });
}

afterEach(() => {
  cleanup();
  vi.unstubAllGlobals();
  vi.useRealTimers();
});

describe("header", () => {
  test("header counts and Apply all exclude discarded and applied", () => {
    const { actions } = renderCard([item(edit("s1")), item(edit("s2"), "discarded"), item(edit("s3"))]);
    expect(within(screen.getByTestId("suggestions")).getByText("3 suggestions")).toBeTruthy();
    const applyAll = button("Apply all (2)");
    expect(applyAll.disabled).toBe(false);

    fireEvent.click(applyAll);
    expect(actions.applyAll).toHaveBeenCalledWith(RUN);
  });

  test("after an apply, the header counts applied and discarded, and still offers the pending", () => {
    renderCard([
      applied(edit("s1")),
      applied(renewalFlag),
      item(edit("s3")),
      item(edit("s4"), "discarded"),
    ]);
    expect(screen.getByText("2 applied · 1 discarded")).toBeTruthy();
    expect(screen.queryByText("4 suggestions")).toBeNull();
    expect(button("Apply all (1)").disabled).toBe(false);
    expect(button("Reject this run")).toBeTruthy();
  });

  test("Apply all waits until the run stops streaming", () => {
    renderCard([item(edit("s1"))], { status: "streaming" });
    expect(button("Apply all (1)").disabled).toBe(true);
  });

  test("one suggestion is counted in the singular", () => {
    renderCard([item(edit("s1"))]);
    expect(screen.getByText("1 suggestion")).toBeTruthy();
    expect(button("Apply all (1)")).toBeTruthy();
  });
});

describe("rows", () => {
  test("a pending edit can be discarded, applied or applied with a comment; its preview shows it", async () => {
    const { actions } = renderCard([item(edit("s1", "Payment terms to Net 45"))]);
    const r = row("s1");
    expect(r.getAttribute("data-status")).toBe("pending");
    expect(within(r).getByText("Payment terms to Net 45")).toBeTruthy();

    fireEvent.click(within(r).getByRole("button", { name: "Discard" }));
    expect(actions.discard).toHaveBeenCalledWith(RUN, "s1");
    fireEvent.click(within(r).getByRole("button", { name: "Apply" }));
    expect(actions.apply).toHaveBeenLastCalledWith(RUN, ["s1"], {});
    fireEvent.click(within(r).getByRole("button", { name: "Apply with comment" }));
    expect(actions.apply).toHaveBeenLastCalledWith(RUN, ["s1"], { withComment: true });

    const preview = within(r).getByTestId("redline").closest("button");
    expect(preview).not.toBeNull();
    await settle(() => fireEvent.click(preview!));
    expect(actions.show).toHaveBeenCalledWith(RUN, "s1");
  });

  test("a flag offers Add comment instead of Apply", () => {
    const { actions } = renderCard([item(renewalFlag)]);
    const r = row(renewalFlag.id);
    expect(within(r).queryByRole("button", { name: "Apply" })).toBeNull();
    expect(within(r).queryByRole("button", { name: "Apply with comment" })).toBeNull();
    expect(within(r).getByText("renews automatically for successive one-year periods", { exact: false })).toBeTruthy();

    fireEvent.click(within(r).getByRole("button", { name: "Add comment" }));
    expect(actions.apply).toHaveBeenCalledWith(RUN, [renewalFlag.id], {});
  });

  test("a discarded suggestion is one line with Undo, which gets the focus", () => {
    const s = edit("s1", "Payment terms to Net 45");
    const { actions, update } = renderCard([item(s)]);
    const discard = within(row("s1")).getByRole("button", { name: "Discard" });
    act(() => discard.focus());
    fireEvent.click(discard);
    update([item(s, "discarded")]);

    const r = row("s1");
    expect(r.getAttribute("data-status")).toBe("discarded");
    expect(within(r).getByText("Payment terms to Net 45 · Discarded")).toBeTruthy();
    expect(within(r).queryByTestId("redline")).toBeNull();
    const undo = within(r).getByRole("button", { name: "Undo" });
    expect(document.activeElement).toBe(undo);

    fireEvent.click(undo);
    expect(actions.undoDiscard).toHaveBeenCalledWith(RUN, "s1");
  });

  test("an applying suggestion shows its preview with a spinner and no actions", () => {
    renderCard([item(edit("s1"), "applying")]);
    const r = row("s1");
    expect(within(r).getByRole("progressbar", { name: "Applying" })).toBeTruthy();
    expect(within(r).getByTestId("redline")).toBeTruthy();
    expect(within(r).queryAllByRole("button")).toEqual([]);
  });

  test("an applied suggestion shows a check and Show; with a comment or unverified, it says so", async () => {
    const s1 = edit("s1", "Payment terms to Net 45");
    const s2 = edit("s2", "Cap liability");
    const { actions } = renderCard([
      applied(s1, { record: record("s1", ["c1"]) }),
      applied(s2, { verified: false }),
    ]);

    const first = row("s1");
    expect(within(first).getByRole("img", { name: "Applied" })).toBeTruthy();
    expect(first.textContent).toContain("Payment terms to Net 45 · with comment");
    expect(within(first).queryByText("Applied · check it in Word")).toBeNull();
    expect(within(row("s2")).getByText("Applied · check it in Word")).toBeTruthy();
    expect(row("s2").textContent).not.toContain("with comment");

    await settle(() => fireEvent.click(within(first).getByRole("button", { name: "Show" })));
    expect(actions.show).toHaveBeenCalledWith(RUN, "s1");
  });

  test("conflict shows Apply to current text, Discard and Copy", async () => {
    const { actions } = renderCard([item(edit("s1"), "conflict")]);
    const r = row("s1");
    expect(within(r).getByText("This text changed after Counsel read it.")).toBeTruthy();

    fireEvent.click(within(r).getByRole("button", { name: "Apply to current text" }));
    expect(actions.apply).toHaveBeenCalledWith(RUN, ["s1"], { reanchor: true });
    fireEvent.click(within(r).getByRole("button", { name: "Discard" }));
    expect(actions.discard).toHaveBeenCalledWith(RUN, "s1");
    await settle(() => fireEvent.click(within(r).getByRole("button", { name: "Copy" })));
    expect(actions.copy).toHaveBeenCalledWith(RUN, "s1");
  });

  test("a flag in conflict offers Discard and Copy: its quote is gone, so applying it again can't succeed", async () => {
    const { actions } = renderCard([item(renewalFlag, "conflict")]);
    const r = row(renewalFlag.id);
    expect(within(r).getByText("This text changed after Counsel read it.")).toBeTruthy();
    expect(within(r).queryByRole("button", { name: "Apply to current text" })).toBeNull();
    expect(within(r).getAllByRole("button").map((b) => b.textContent)).toEqual(["Discard", "Copy"]);

    await settle(() => fireEvent.click(within(r).getByRole("button", { name: "Copy" })));
    expect(actions.copy).toHaveBeenCalledWith(RUN, renewalFlag.id);
  });

  test("failed and blocked show their message and Copy", () => {
    renderCard([
      item(edit("s1"), "failed", { messageKey: "suggestion.failed.not_placed" }),
      item(edit("s2"), "failed", { messageKey: "suggestion.failed.office_error" }),
      item(edit("s3"), "blocked", { messageKey: "suggestion.blocked.locked" }),
      item(edit("s4"), "blocked", { messageKey: "suggestion.blocked.read_only" }),
    ]);
    const messages = {
      s1: "Counsel couldn't place this change. Copy it instead.",
      s2: "Word couldn't apply this change.",
      s3: "This text is in a locked field.",
      s4: "This document is read-only.",
    };
    for (const [id, message] of Object.entries(messages)) {
      expect(within(row(id)).getByText(message)).toBeTruthy();
      expect(within(row(id)).getByRole("button", { name: "Copy" })).toBeTruthy();
      expect(within(row(id)).queryByRole("button", { name: "Apply" })).toBeNull();
    }
  });

  test("a rejected suggestion is one line, with a note when it couldn't be fully undone", () => {
    renderCard([
      item(edit("s1", "Payment terms to Net 45"), "rejected"),
      item(edit("s2", "Cap liability"), "rejected", { messageKey: "suggestion.rejectUnverified" }),
    ]);
    expect(within(row("s1")).getByText("Payment terms to Net 45 · Rejected")).toBeTruthy();
    expect(within(row("s1")).queryAllByRole("button")).toEqual([]);
    expect(within(row("s2")).getByText("Cap liability · Rejected")).toBeTruthy();
    expect(row("s2").textContent).toContain("check it in Word");
  });

  test("risk tags render for tagged edits", () => {
    const tags = ["amount", "date", "deletion", "contact"] as const;
    renderCard([item(edit("s1", "Net 45", { riskTags: [...tags] })), item(edit("s2"))]);
    expect(within(row("s1")).getByText("Changes an amount")).toBeTruthy();
    expect(within(row("s1")).getByText("Changes a date")).toBeTruthy();
    expect(within(row("s1")).getByText("Deletes text")).toBeTruthy();
    expect(within(row("s1")).getByText("Adds a link or contact")).toBeTruthy();
    expect(within(row("s2")).queryByText("Changes an amount")).toBeNull();
  });

  test("titles, rationale and previews are text, never markup", () => {
    const markup = "<b>bold</b><img src=x onerror=alert(1)>";
    const markupInsert: Suggestion = {
      ...noticesInsert,
      baseText: markup,
      quote: markup,
      paragraph: { position: "after", text: markup },
    };
    const markupDelete: Suggestion = { ...lateInterestDelete, baseText: markup, quote: markup };
    renderCard([
      item(edit("s1", `Title ${markup}`, { rationale: `Why ${markup}` })),
      item(renewalFlag),
      item(markupInsert),
      item(markupDelete),
    ]);
    const card = screen.getByTestId("suggestions");
    expect(card.textContent).toContain(`Title ${markup}`);
    expect(card.textContent).toContain(`Why ${markup}`);
    expect(row(markupInsert.id).textContent).toContain(`After “${markup}”${markup}`);
    expect(row(markupDelete.id).textContent).toContain(markup);
    expect(card.querySelector("b, img")).toBeNull();
  });
});

describe("paragraph rows", () => {
  const NOTICES = noticesInsert.paragraph?.text ?? "";
  const LATE_INTEREST = lateInterestDelete.baseText;
  const preview = (id: string) => within(row(id)).getByTestId("paragraph-preview");
  const marked = (id: string, tag: "ins" | "del") =>
    [...preview(id).querySelectorAll(tag)].map((el) => el.textContent);

  test("an insert row previews the new paragraph after its anchor", async () => {
    const before = insertSuggestion({
      id: "p-s3",
      pid: "nw-13",
      title: "Add a term heading",
      position: "before",
      text: "Term.",
      quote: "This Agreement begins on the Effective Date",
    });
    const { actions } = renderCard([item(noticesInsert), item(before)]);

    const anchor = "After “This Agreement is the Parties’ entire agreement”";
    expect(within(preview("p-s1")).getByText(anchor)).toBeTruthy();
    expect(marked("p-s1", "ins")).toEqual([NOTICES]);
    expect(within(preview("p-s1")).getByRole("img", { name: `inserted paragraph: ${NOTICES}` })).toBeTruthy();
    expect(within(preview("p-s3")).getByText("Before “This Agreement begins on the Effective Date”")).toBeTruthy();
    expect(marked("p-s3", "ins")).toEqual(["Term."]);

    const r = row("p-s1");
    fireEvent.click(within(r).getByRole("button", { name: "Discard" }));
    expect(actions.discard).toHaveBeenCalledWith(RUN, "p-s1");
    fireEvent.click(within(r).getByRole("button", { name: "Apply with comment" }));
    expect(actions.apply).toHaveBeenLastCalledWith(RUN, ["p-s1"], { withComment: true });
    fireEvent.click(within(r).getByRole("button", { name: "Apply" }));
    expect(actions.apply).toHaveBeenLastCalledWith(RUN, ["p-s1"], {});
    expect(within(r).queryByRole("button", { name: "Add comment" })).toBeNull();

    await settle(() => fireEvent.click(within(r).getByTitle(t("suggestion.showInWord"))));
    expect(actions.show).toHaveBeenCalledWith(RUN, "p-s1");
  });

  test("a long paragraph is cut at 240 characters in its preview", () => {
    const sentence = "Either Party may terminate this Agreement for convenience on written notice. ";
    const text = `${sentence.repeat(4)}End.`;
    // The first 240 characters: three sentences of 77 characters, then 9 more, even mid-word.
    const shown = `${sentence.repeat(3)}Either Pa`;
    const long = insertSuggestion({ id: "p-s3", pid: "nw-renewal", title: "Add termination", text });
    const struck = { ...lateInterestDelete, baseText: text, quote: "Either Party" };
    renderCard([item(long), item(struck)]);

    expect(marked("p-s3", "ins")).toEqual([shown]);
    expect(preview("p-s3").textContent?.endsWith(`${shown}…`)).toBe(true);
    expect(within(preview("p-s3")).getByRole("img", { name: `inserted paragraph: ${shown}…` })).toBeTruthy();
    expect(marked("p-s2", "del")).toEqual([shown]);
    expect(preview("p-s2").textContent).toBe(`${shown}…`);
  });

  test("a delete row previews the struck paragraph and says it deletes text", () => {
    const untagged: Suggestion = {
      ...deleteSuggestion({ id: "p-s4", pid: "nw-27", title: "Remove the damages exclusion" }),
      riskTags: [],
    };
    const { actions } = renderCard([item(lateInterestDelete), item(untagged)]);

    expect(marked("p-s2", "del")).toEqual([LATE_INTEREST]);
    expect(marked("p-s2", "ins")).toEqual([]);
    expect(within(preview("p-s2")).getByRole("img", { name: `deleted paragraph: ${LATE_INTEREST}` })).toBeTruthy();
    // Said once, whether or not the agent tagged it.
    expect(within(row("p-s2")).getAllByText("Deletes text")).toHaveLength(1);
    expect(within(row("p-s4")).getAllByText("Deletes text")).toHaveLength(1);

    const r = row("p-s2");
    fireEvent.click(within(r).getByRole("button", { name: "Apply with comment" }));
    expect(actions.apply).toHaveBeenLastCalledWith(RUN, ["p-s2"], { withComment: true });
    fireEvent.click(within(r).getByRole("button", { name: "Apply" }));
    expect(actions.apply).toHaveBeenLastCalledWith(RUN, ["p-s2"], {});
  });

  test("a paragraph suggestion in conflict offers only Discard and Copy", async () => {
    const { actions } = renderCard([item(noticesInsert, "conflict"), item(lateInterestDelete, "conflict")]);

    for (const id of ["p-s1", "p-s2"]) {
      const r = row(id);
      expect(preview(id)).toBeTruthy();
      expect(within(r).getAllByRole("button").map((b) => b.textContent)).toEqual(["Discard", "Copy"]);
    }
    await settle(() => fireEvent.click(within(row("p-s2")).getByRole("button", { name: "Copy" })));
    expect(actions.copy).toHaveBeenCalledWith(RUN, "p-s2");
  });

  test("a paragraph suggestion in conflict says it may already be there, before the lawyer copies it", () => {
    renderCard([item(noticesInsert, "conflict"), item(lateInterestDelete, "conflict"), item(edit("s1"), "conflict")]);

    const paragraphConflict =
      "Counsel couldn't place this paragraph as drafted, or it's already in the document. " +
      "Check the document before copying it.";
    for (const id of ["p-s1", "p-s2"]) {
      expect(within(row(id)).getByText(paragraphConflict)).toBeTruthy();
      expect(within(row(id)).queryByText(t("suggestion.conflict"))).toBeNull();
    }
    expect(within(row("s1")).getByText("This text changed after Counsel read it.")).toBeTruthy();
    expect(within(row("s1")).queryByText(paragraphConflict)).toBeNull();
  });
});

describe("Show and Copy", () => {
  test("a Show that Word fails says so", async () => {
    const { actions } = renderCard([applied(edit("s1"))]);
    actions.show.mockRejectedValueOnce(new Error("GeneralException"));
    await settle(() => fireEvent.click(within(row("s1")).getByRole("button", { name: "Show" })));
    expect(within(row("s1")).getByText(t("office.generic"))).toBeTruthy();
  });

  test("a Show whose text changed or is gone says so, as a citation does", async () => {
    const { actions } = renderCard([applied(edit("s1")), item(edit("s2"))]);
    actions.show.mockResolvedValueOnce("textChanged");
    await settle(() => fireEvent.click(within(row("s1")).getByRole("button", { name: "Show" })));
    const notice = within(row("s1")).getByText(t("citation.changed"));
    expect(notice.closest("[aria-live='polite']")).not.toBeNull();

    await settle(() => fireEvent.click(within(row("s1")).getByRole("button", { name: "Show" })));
    expect(within(row("s1")).queryByText(t("citation.changed"))).toBeNull();

    actions.show.mockResolvedValueOnce("missing");
    await settle(() => fireEvent.click(within(row("s2")).getByTitle(t("suggestion.showInWord"))));
    expect(within(row("s2")).getByText("Counsel can't find this text in the document now.")).toBeTruthy();
    expect(within(row("s2")).queryByText(t("citation.changed"))).toBeNull();
  });

  test("Copy confirms briefly, and says so when copying fails", async () => {
    vi.useFakeTimers({ toFake: ["setTimeout", "clearTimeout"] });
    const { actions } = renderCard([item(edit("s1"), "conflict"), item(edit("s2"), "failed")]);
    await act(async () => {
      fireEvent.click(within(row("s1")).getByRole("button", { name: "Copy" }));
      await Promise.resolve();
    });
    const confirmation = within(row("s1")).getByText("Copied");
    expect(confirmation.closest("[aria-live='polite']")).not.toBeNull();
    act(() => {
      vi.advanceTimersByTime(3000);
    });
    expect(within(row("s1")).queryByText("Copied")).toBeNull();

    actions.copy.mockRejectedValueOnce(new Error("denied"));
    await act(async () => {
      fireEvent.click(within(row("s2")).getByRole("button", { name: "Copy" }));
      await Promise.resolve();
    });
    expect(within(row("s2")).queryByText("Copied")).toBeNull();
    expect(within(row("s2")).getByText("Counsel couldn't copy this change.")).toBeTruthy();
  });
});

describe("focus", () => {
  test("focusing a row focuses its suggestion; leaving the card clears it", () => {
    const { actions } = renderCard([item(edit("s1")), item(edit("s2"))]);
    act(() => within(row("s2")).getByRole("button", { name: "Apply" }).focus());
    expect(actions.focus).toHaveBeenLastCalledWith(RUN, "s2");
    fireEvent.click(row("s1"));
    expect(actions.focus).toHaveBeenLastCalledWith(RUN, "s1");

    act(() => button("Elsewhere").focus());
    expect(actions.focus).toHaveBeenLastCalledWith(RUN, undefined);
  });
});

describe("Reject this run", () => {
  test("Reject this run asks for confirmation with the count", async () => {
    const { actions } = renderCard([applied(edit("s1")), applied(edit("s2")), item(edit("s3"), "discarded")]);
    expect(screen.getByText("2 applied · 1 discarded")).toBeTruthy();
    await settle(() => fireEvent.click(button("Reject this run")));

    const dialog = screen.getByRole("dialog");
    expect(within(dialog).getByText("Reject this run?")).toBeTruthy();
    const body = "Counsel will reject the 2 changes it made in this run. Your own edits stay.";
    expect(within(dialog).getByText(body)).toBeTruthy();
    await settle(() => fireEvent.click(within(dialog).getByRole("button", { name: "Cancel" })));
    expect(actions.rejectRun).not.toHaveBeenCalled();
    expect(screen.queryByRole("dialog")).toBeNull();

    await settle(() => fireEvent.click(button("Reject this run")));
    await settle(() => fireEvent.click(within(screen.getByRole("dialog")).getByRole("button", { name: "Reject" })));
    expect(actions.rejectRun).toHaveBeenCalledWith(RUN);
    expect(screen.queryByRole("dialog")).toBeNull();
  });

  test("counts one change in the singular", async () => {
    renderCard([applied(edit("s1")), item(edit("s2"), "failed")]);
    await settle(() => fireEvent.click(button("Reject this run")));
    expect(screen.getByText("Counsel will reject the 1 change it made in this run. Your own edits stay.")).toBeTruthy();
  });

  test("is disabled while a suggestion is applying, and while a reject is in flight", async () => {
    const { actions, update } = renderCard([applied(edit("s1")), item(edit("s2"), "applying")]);
    const reject = button("Reject this run");
    expect(reject.getAttribute("aria-disabled")).toBe("true");
    await settle(() => fireEvent.click(reject));
    expect(screen.queryByRole("dialog")).toBeNull();

    let finish = () => undefined as void;
    actions.rejectRun.mockImplementationOnce(() => new Promise<void>((resolve) => (finish = resolve)));
    update([applied(edit("s1")), applied(edit("s2"))]);
    await settle(() => fireEvent.click(button("Reject this run")));
    await settle(() => fireEvent.click(within(screen.getByRole("dialog")).getByRole("button", { name: "Reject" })));
    expect(button("Reject this run").getAttribute("aria-disabled")).toBe("true");
    await settle(() => finish());
    expect(button("Reject this run").getAttribute("aria-disabled")).not.toBe("true");
  });

  test("Esc closes the dialog and goes no further", async () => {
    const onWindowKeyDown = vi.fn<(event: KeyboardEvent) => void>();
    window.addEventListener("keydown", onWindowKeyDown);
    try {
      renderCard([applied(edit("s1"))]);
      await settle(() => fireEvent.click(button("Reject this run")));
      await settle(() => fireEvent.keyDown(screen.getByRole("dialog"), { key: "Escape" }));
      expect(screen.queryByRole("dialog")).toBeNull();
      expect(onWindowKeyDown).not.toHaveBeenCalled();
    } finally {
      window.removeEventListener("keydown", onWindowKeyDown);
    }
  });

  test("shows what the reject couldn't do, and announces what was left alone", () => {
    const { update } = renderCard([applied(edit("s1"))]);
    update([item(edit("s1"), "rejected")], { rejectNotice: { leftAlone: 2, unverified: 1, commentsKept: 1 } });
    const leftAlone = "Counsel left the changes of 2 suggestions in place: it couldn't undo them safely. Check them in Word.";
    const card = screen.getByTestId("suggestions");
    expect(within(card).getAllByText(leftAlone).length).toBeGreaterThan(0);
    expect(within(card).getByText("1 change couldn't be fully undone; check it in Word.")).toBeTruthy();
    expect(within(card).getByText("1 comment with replies was kept.")).toBeTruthy();
    expect(announcer().textContent).toContain(leftAlone);

    update([applied(edit("s1"))], { rejectNotice: { leftAlone: 1, unverified: 0, commentsKept: 0 } });
    const one = "Counsel left the changes of 1 suggestion in place: it couldn't undo them safely. Check them in Word.";
    expect(within(card).getAllByText(one).length).toBeGreaterThan(0);
  });

  test("a reject that failed says so", () => {
    renderCard([applied(edit("s1"))], { actionError: { key: "suggestions.rejectFailed" } });
    const failed = "Counsel couldn't finish rejecting this run. Check the tracked changes in Word.";
    // Shown in the card, and announced.
    expect(screen.getAllByText(failed)).toHaveLength(2);
    expect(announcer().textContent).toBe(failed);
  });
});

describe("announcements and motion", () => {
  test("announces '3 suggestions ready' once", () => {
    const three = [item(edit("s1")), item(edit("s2")), item(edit("s3"))];
    const { update } = renderCard(three, { status: "streaming" });
    expect(announcer().getAttribute("aria-live")).toBe("polite");
    expect(announcer().textContent).toBe("");

    update(three, { status: "completed" });
    expect(announcer().textContent).toBe("3 suggestions ready");

    update([item(edit("s1")), item(edit("s2"), "discarded"), item(edit("s3"))], { status: "completed" });
    expect(announcer().textContent).toBe("3 suggestions ready");
  });

  test("announces the changes applied once per batch", () => {
    const { update } = renderCard([item(edit("s1")), item(edit("s2")), item(edit("s3"))]);
    update([item(edit("s1"), "applying"), item(edit("s2"), "applying"), item(edit("s3"))]);
    update([applied(edit("s1")), item(edit("s2"), "applying"), item(edit("s3"))]);
    expect(announcer().textContent).not.toContain("applied");

    update([applied(edit("s1")), applied(edit("s2")), item(edit("s3"))]);
    expect(announcer().textContent).toBe("2 changes applied");

    update([applied(edit("s1")), applied(edit("s2")), item(edit("s3"), "applying")]);
    update([applied(edit("s1")), applied(edit("s2")), applied(edit("s3"))]);
    expect(announcer().textContent).toBe("1 change applied");
  });

  test("Apply all gets one sheen when the run completes; none with reduced motion", () => {
    const pending = [item(edit("s1"))];
    const { update } = renderCard(pending, { status: "streaming" });
    expect(screen.queryByTestId("sheen")).toBeNull();
    update(pending, { status: "completed" });
    expect(screen.queryByTestId("sheen")).not.toBeNull();
    cleanup();

    vi.stubGlobal("matchMedia", (query: string) => ({
      matches: query === "(prefers-reduced-motion: reduce)",
      media: query,
      addEventListener: () => undefined,
      removeEventListener: () => undefined,
    }));
    const reduced = renderCard(pending, { status: "streaming" });
    reduced.update(pending, { status: "completed" });
    expect(screen.queryByTestId("sheen")).toBeNull();
  });
});
