import { FluentProvider, webLightTheme } from "@fluentui/react-components";
import { CounselError, createFakeWordDocument, northwindMsa } from "@counsel/office-gateway";
import { act, cleanup, fireEvent, render, screen, within } from "@testing-library/react";
import { afterEach, describe, expect, test, vi } from "vitest";
import { App } from "../src/app/App";
import { QuestionCard, type QuestionCardProps } from "../src/features/questions/QuestionCard";
import { t } from "../src/strings/t";
import type { RunQuestion, ThreadRun } from "../src/thread/threadStore";
import {
  askingStep,
  completed,
  fakeHost,
  fakeService,
  memoryStore,
  questionEvent,
  termSheetOptions,
} from "./threadHarness";

const question = (questionId: string, init: Partial<RunQuestion> = {}): RunQuestion => ({
  questionId,
  index: 1,
  total: 2,
  prompt: "Which term sheet should I use?",
  options: termSheetOptions,
  allowFreeText: false,
  status: "open",
  ...init,
});
const renewalOptions = [
  { id: "annual", label: "Renews every year" },
  { id: "none", label: "No renewal" },
];
const renewal = question("q2", {
  index: 2,
  prompt: "How should renewal work?",
  options: renewalOptions,
  allowFreeText: true,
});

const runAsking = (questions: RunQuestion[], patch: Partial<ThreadRun> = {}): ThreadRun => ({
  localId: "local-1",
  runId: "run-1",
  prompt: "Conform",
  sources: [],
  status: "streaming",
  steps: [],
  answer: "",
  citations: [],
  ordinals: {},
  suggestions: [],
  questions,
  warnings: [],
  ...patch,
});

function renderCard(questions: RunQuestion[]) {
  const onAnswer = vi.fn<QuestionCardProps["onAnswer"]>();
  const onSkipAll = vi.fn<QuestionCardProps["onSkipAll"]>();
  const card = (next: RunQuestion[]) => (
    <FluentProvider theme={webLightTheme}>
      <QuestionCard run={runAsking(next)} onAnswer={onAnswer} onSkipAll={onSkipAll} />
    </FluentProvider>
  );
  const view = render(card(questions));
  return { onAnswer, onSkipAll, update: (next: RunQuestion[]) => view.rerender(card(next)) };
}

/** Runs `fn`, then lets every pending promise chain settle, inside `act`. */
async function settle(fn: () => void = () => undefined): Promise<void> {
  await act(async () => {
    fn();
    await new Promise<void>((resolve) => setTimeout(resolve, 0));
  });
}

/** The pane on a fake service and the Northwind MSA. */
function renderApp() {
  const { api, feed } = fakeService();
  render(
    <FluentProvider theme={webLightTheme}>
      <App host={fakeHost(createFakeWordDocument(northwindMsa))} api={api} storage={memoryStore()} />
    </FluentProvider>,
  );
  return { api, feed };
}

const prompt = () => screen.getByRole<HTMLTextAreaElement>("textbox", { name: "Ask Counsel anything" });
const card = () => screen.queryByTestId("question-card");
const listbox = () => screen.getByRole("listbox");
const options = () => within(listbox()).getAllByRole("option");
const activeOption = () => options().find((o) => o.getAttribute("aria-selected") === "true");
const freeText = () => screen.getByRole<HTMLInputElement>("textbox", { name: t("question.other") });
const button = (name: string) => screen.getByRole<HTMLButtonElement>("button", { name });

/** Types `text` in the composer and sends it, then waits until the run is streaming. */
async function ask(text = "Conform this MSA") {
  fireEvent.change(prompt(), { target: { value: text } });
  await settle(() => fireEvent.keyDown(prompt(), { key: "Enter" }));
}

afterEach(() => {
  cleanup();
  vi.restoreAllMocks();
  vi.unstubAllGlobals();
});

describe("QuestionCard", () => {
  test("shows 1 of 2, the prompt and numbered options", () => {
    renderCard([question("q1"), renewal]);

    expect(screen.getByText("1 of 2")).toBeTruthy();
    expect(screen.getByRole("listbox", { name: "Which term sheet should I use?" })).toBeTruthy();
    expect(options().map((o) => o.textContent)).toEqual(["1.Term Sheet v3", "2.Term Sheet v2"]);
    // The number isn't part of the option's name.
    expect(screen.getByRole("option", { name: "Term Sheet v3" })).toBe(options()[0]);
    expect(activeOption()).toBe(options()[0]);
    expect(screen.queryByRole("textbox", { name: t("question.other") })).toBeNull();
    for (const name of ["Previous question", "Next question", "Skip all questions", "Skip"]) {
      expect(button(name)).toBeTruthy();
    }
  });

  test("‹ › move between the open questions, and an answer moves on to the next", () => {
    const { update } = renderCard([question("q1"), renewal]);
    expect(button("Previous question").getAttribute("aria-disabled")).toBe("true");

    fireEvent.click(button("Next question"));
    expect(screen.getByText("2 of 2")).toBeTruthy();
    expect(screen.getByRole("listbox", { name: "How should renewal work?" })).toBeTruthy();
    expect(button("Next question").getAttribute("aria-disabled")).toBe("true");

    fireEvent.click(button("Previous question"));
    expect(screen.getByText("1 of 2")).toBeTruthy();

    update([question("q1", { status: "sending", answer: { optionId: "v3" } }), renewal]);
    expect(screen.getByText("2 of 2")).toBeTruthy();
    expect(button("Previous question").getAttribute("aria-disabled")).toBe("true");
  });

  test("arrow keys and Enter choose an option", () => {
    const { onAnswer } = renderCard([question("q1"), renewal]);

    fireEvent.keyDown(listbox(), { key: "ArrowDown" });
    expect(activeOption()?.textContent).toBe("2.Term Sheet v2");
    expect(listbox().getAttribute("aria-activedescendant")).toBe(activeOption()?.id);
    // The last option stays active: there's no free text to move to.
    fireEvent.keyDown(listbox(), { key: "ArrowDown" });
    expect(activeOption()?.textContent).toBe("2.Term Sheet v2");
    fireEvent.keyDown(listbox(), { key: "ArrowUp" });
    fireEvent.keyDown(listbox(), { key: "ArrowDown" });
    expect(onAnswer).not.toHaveBeenCalled();

    fireEvent.keyDown(listbox(), { key: "Enter" });
    expect(onAnswer).toHaveBeenCalledWith("q1", { optionId: "v2" });

    fireEvent.click(screen.getByRole("option", { name: "Term Sheet v3" }));
    expect(onAnswer).toHaveBeenLastCalledWith("q1", { optionId: "v3" });
  });

  test("typing something else sends text", () => {
    const { onAnswer } = renderCard([question("q1", { allowFreeText: true })]);
    act(() => listbox().focus());

    // The field is the list's last item: ↓ past the last option moves into it, ↑ moves back.
    fireEvent.keyDown(listbox(), { key: "ArrowDown" });
    fireEvent.keyDown(listbox(), { key: "ArrowDown" });
    expect(document.activeElement).toBe(freeText());
    expect(activeOption()).toBeUndefined();
    expect(freeText().placeholder).toBe("Type something else…");
    fireEvent.keyDown(freeText(), { key: "ArrowUp" });
    expect(document.activeElement).toBe(listbox());
    expect(activeOption()?.textContent).toBe("2.Term Sheet v2");

    fireEvent.change(freeText(), { target: { value: "   " } });
    fireEvent.keyDown(freeText(), { key: "Enter" });
    fireEvent.change(freeText(), { target: { value: "  Use v4 " } });
    fireEvent.keyDown(freeText(), { key: "Enter", isComposing: true });
    expect(onAnswer).not.toHaveBeenCalled();

    fireEvent.keyDown(freeText(), { key: "Enter" });
    expect(onAnswer).toHaveBeenCalledWith("q1", { text: "Use v4" });
  });

  test("Skip and Esc skip the current question", () => {
    const { onAnswer } = renderCard([question("q1"), renewal]);

    fireEvent.click(button("Skip"));
    expect(onAnswer).toHaveBeenLastCalledWith("q1", { skipped: true });

    fireEvent.click(button("Next question"));
    const notPrevented = fireEvent.keyDown(freeText(), { key: "Escape" });
    expect(notPrevented).toBe(false);
    expect(onAnswer).toHaveBeenLastCalledWith("q2", { skipped: true });

    // An Esc that cancels an IME composition is the composition's.
    fireEvent.keyDown(freeText(), { key: "Escape", keyCode: 229 });
    expect(onAnswer).toHaveBeenCalledTimes(2);
  });

  test("close skips all open questions", () => {
    const { onAnswer, onSkipAll } = renderCard([question("q1"), renewal]);

    fireEvent.click(button("Skip all questions"));

    expect(onSkipAll).toHaveBeenCalledTimes(1);
    expect(onAnswer).not.toHaveBeenCalled();
  });

  test("the icon buttons show their names in a tooltip on hover and on focus", async () => {
    renderCard([question("q1"), renewal]);
    // Past the tooltip's show and hide delays.
    const wait = () => act(() => new Promise<void>((resolve) => setTimeout(resolve, 300)));
    const tooltips = () => screen.queryAllByRole("tooltip", { hidden: true }).map((tooltip) => tooltip.textContent);

    for (const name of ["Previous question", "Next question", "Skip all questions"]) {
      fireEvent.pointerEnter(button(name));
      await wait();
      expect(tooltips()).toEqual([name]);
      fireEvent.pointerLeave(button(name));
      await wait();
      expect(tooltips()).toEqual([]);
    }

    fireEvent.focus(button("Skip all questions"));
    await wait();
    expect(tooltips()).toEqual(["Skip all questions"]);
  });

  test("with reduced motion the card appears without rising", () => {
    renderCard([question("q1")]);
    expect(card()?.style.transform).toBe("translateY(12px)");
    expect(card()?.style.opacity).toBe("0");
    cleanup();

    vi.stubGlobal("matchMedia", (query: string) => ({
      matches: query === "(prefers-reduced-motion: reduce)",
      media: query,
      addEventListener: () => undefined,
      removeEventListener: () => undefined,
    }));
    renderCard([question("q1")]);

    expect(["", "none"]).toContain(card()?.style.transform);
    expect(["", "1"]).toContain(card()?.style.opacity);
  });
});

describe("questions in the pane", () => {
  test("Esc skips the question and doesn't stop the run", async () => {
    const { api, feed } = renderApp();
    await settle();
    await ask();
    await settle(() => feed().push([1, askingStep(1)], [2, questionEvent("q1")]));

    const notPrevented = fireEvent.keyDown(listbox(), { key: "Escape" });
    await settle();

    expect(notPrevented).toBe(false);
    expect(api.answerQuestion).toHaveBeenCalledWith("run-1", { questionId: "q1", skipped: true });
    expect(api.cancelRun).not.toHaveBeenCalled();
    expect(card()).toBeNull();

    // Outside the card, Esc still stops the run.
    await settle(() => fireEvent.keyDown(document.body, { key: "Escape" }));
    expect(api.cancelRun).toHaveBeenCalledWith("run-1");
  });

  test("the card sits above the composer while the run waits; the run lists the answers", async () => {
    const { api, feed } = renderApp();
    await settle();
    await ask();
    expect(card()).toBeNull();

    const renewalQuestion = questionEvent("q2", {
      index: 2,
      total: 3,
      prompt: "How should renewal work?",
      options: renewalOptions,
      allowFreeText: true,
    });
    const indemnityQuestion = questionEvent("q3", {
      index: 3,
      total: 3,
      prompt: "Flag the indemnity?",
      options: [{ id: "y", label: "Yes" }],
    });
    await settle(() =>
      feed().push(
        [1, askingStep(3)],
        [2, questionEvent("q1", { total: 3 })],
        [3, renewalQuestion],
        [4, indemnityQuestion],
      ),
    );
    expect(card()?.compareDocumentPosition(prompt())).toBe(Node.DOCUMENT_POSITION_FOLLOWING);

    await settle(() => fireEvent.click(screen.getByRole("option", { name: "Term Sheet v3" })));
    expect(api.answerQuestion).toHaveBeenLastCalledWith("run-1", { questionId: "q1", optionId: "v3" });
    expect(screen.getByText("2 of 3")).toBeTruthy();

    fireEvent.change(freeText(), { target: { value: "Only if both agree" } });
    await settle(() => fireEvent.keyDown(freeText(), { key: "Enter" }));
    expect(screen.getByText("3 of 3")).toBeTruthy();
    await settle(() => fireEvent.click(button("Skip")));
    expect(card()).toBeNull();

    const answered = within(screen.getByTestId("run")).getByTestId("answered-questions");
    expect(within(answered).getAllByRole("listitem").map((item) => item.textContent)).toEqual([
      "Which term sheet should I use? · Term Sheet v3",
      "How should renewal work? · Only if both agree",
      "Flag the indemnity? · Skipped",
    ]);

    await settle(() => feed().push([5, askingStep(3, "done")], [6, completed]));
    expect(screen.getByTestId("answered-questions")).toBeTruthy();
  });

  test("a failed answer keeps the question in the card and says so", async () => {
    const { api, feed } = renderApp();
    api.answerQuestion.mockRejectedValueOnce(
      new CounselError({ kind: "api", userMessageKey: "run.failed.server_error", debug: { status: 500 } }),
    );
    await settle();
    await ask();
    await settle(() => feed().push([1, askingStep(1)], [2, questionEvent("q1", { total: 1 })]));

    await settle(() => fireEvent.click(screen.getByRole("option", { name: "Term Sheet v3" })));

    expect(within(card()!).getByText(t("question.failed"))).toBeTruthy();
    expect(screen.getByRole("listbox", { name: "Which term sheet should I use?" })).toBeTruthy();

    await settle(() => fireEvent.click(screen.getByRole("option", { name: "Term Sheet v3" })));
    expect(card()).toBeNull();
    expect(screen.queryByText(t("question.failed"))).toBeNull();
  });

  test("the card takes focus from the empty composer and gives it back once answered", async () => {
    const { feed } = renderApp();
    await settle();
    act(() => prompt().focus());
    await ask();
    await settle(() => feed().push([1, askingStep(1)], [2, questionEvent("q1", { total: 1 })]));

    expect(document.activeElement).toBe(listbox());

    await settle(() => fireEvent.keyDown(listbox(), { key: "Enter" }));
    expect(card()).toBeNull();
    expect(document.activeElement).toBe(prompt());
  });

  test("the card leaves focus with a lawyer typing in the composer", async () => {
    const { feed } = renderApp();
    await settle();
    act(() => prompt().focus());
    await ask();
    fireEvent.change(prompt(), { target: { value: "Then check renewal" } });

    await settle(() => feed().push([1, askingStep(1)], [2, questionEvent("q1", { total: 1 })]));

    expect(card()).not.toBeNull();
    expect(document.activeElement).toBe(prompt());
  });
});
