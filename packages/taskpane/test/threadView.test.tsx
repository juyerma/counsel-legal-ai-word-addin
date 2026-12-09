import { FluentProvider, webLightTheme } from "@fluentui/react-components";
import {
  CounselError,
  createFakeWordDocument,
  createMemoryDocumentSettings,
  mutualNda,
  northwindMsa,
  type FakeWordDocument,
} from "@counsel/office-gateway";
import type { AgentInfo, RunEvent } from "@counsel/shared";
import { act, cleanup, fireEvent, render, screen, within } from "@testing-library/react";
import { afterEach, describe, expect, it, vi } from "vitest";
import { AGENTS_WAIT_MS } from "../src/agents/agentsStore";
import { App } from "../src/app/App";
import { ThreadView } from "../src/features/thread/ThreadView";
import { t } from "../src/strings/t";
import { createSuggestionActions, type SuggestionActions } from "../src/thread/suggestionActions";
import {
  cancelled,
  citation,
  completed,
  conformer,
  deferred,
  delta,
  fakeHost,
  fakeService,
  liabilitySuggestion,
  libraryDocs,
  memoryStore,
  paymentSuggestion,
  savedRun,
  savedThread,
  setupThread,
  sourceOf,
  suggestionEvent,
  termSheetV2,
  termSheetV3,
  THREAD_ID,
} from "./threadHarness";

const step = (stepId: string, label: string, status: "started" | "done" | "failed"): RunEvent => ({
  type: "agent.step",
  stepId,
  kind: "tool",
  label,
  status,
});

/** Runs `fn`, then lets every pending promise chain settle, inside `act`. */
async function settle(fn: () => void = () => undefined): Promise<void> {
  await act(async () => {
    fn();
    await new Promise<void>((resolve) => setTimeout(resolve, 0));
  });
}

/** The pane on a fake service and the fake Word document (a mutual NDA unless `document` is given). */
function renderApp(opts: { document?: FakeWordDocument; onReconnect?: () => Promise<void> } = {}) {
  const { api, feed } = fakeService();
  const doc = opts.document ?? createFakeWordDocument(mutualNda);
  const view = render(
    <FluentProvider theme={webLightTheme}>
      <App host={fakeHost(doc)} api={api} onReconnect={opts.onReconnect} storage={memoryStore()} />
    </FluentProvider>,
  );
  return { api, feed, doc, view };
}

let created: SuggestionActions[] = [];

/** A ThreadView over its own thread store, for driving the store directly. */
function renderThreadView() {
  const ctx = setupThread();
  const actions = createSuggestionActions({ store: ctx.store, host: ctx.host });
  created.push(actions);
  const onPickPrompt = vi.fn<(prompt: string) => void>();
  render(
    <FluentProvider theme={webLightTheme}>
      <ThreadView store={ctx.store} actions={actions} doc={ctx.document} onPickPrompt={onPickPrompt} />
    </FluentProvider>,
  );
  return { ...ctx, actions, onPickPrompt };
}

const prompt = () => screen.getByRole<HTMLTextAreaElement>("textbox", { name: "Ask Counsel anything" });
const liveRegion = () => screen.getByRole("status");
const newThread = () => screen.getByRole<HTMLButtonElement>("button", { name: t("thread.new") });
const runBlocks = () => screen.queryAllByTestId("run");
const sendButton = () => screen.getByRole<HTMLButtonElement>("button", { name: t("composer.send") });

/** Types `question` and presses Enter, then waits until the run is streaming. */
async function ask(question = "What is the term?") {
  fireEvent.change(prompt(), { target: { value: question } });
  await settle(() => fireEvent.keyDown(prompt(), { key: "Enter" }));
}

afterEach(() => {
  cleanup();
  for (const actions of created) actions.dispose();
  created = [];
  vi.restoreAllMocks();
});

describe("ThreadView", () => {
  it("with no runs, shows the mark and three prompt pills", () => {
    const { onPickPrompt } = renderThreadView();
    const pills = within(screen.getByRole("list", { name: t("empty.prompts") })).getAllByRole("button");
    expect(pills.map((p) => p.textContent)).toEqual([
      "Summarize key terms",
      "Find missing or inconsistent clauses",
      "Run against a playbook",
    ]);
    expect(screen.getByText("C")).toBeTruthy();

    fireEvent.click(pills[1]!);
    expect(onPickPrompt).toHaveBeenCalledWith("Find missing or inconsistent clauses");
  });

  it("the answer is rendered as text, never HTML", async () => {
    const { store, feed } = renderThreadView();
    const markup = "<b>bold</b> <img src=x onerror=alert(1)>";
    await settle(() => void store.getState().send({ prompt: "What is the term?" }));
    await settle(() => feed().push([1, delta(`See ${markup} here.`)], [2, completed]));

    const answer = screen.getByTestId("answer");
    expect(answer.textContent).toBe(`See ${markup} here.`);
    expect(answer.querySelector("b")).toBeNull();
    expect(document.querySelector("img")).toBeNull();
  });

  it("each run shows the lawyer's message with its agent chip; earlier runs stay", async () => {
    const { store, feed } = renderThreadView();
    await settle(() => void store.getState().send({ prompt: "Conform this document.", agent: conformer }));
    await settle(() => feed("run-1").push([1, delta("First answer.")], [2, completed]));
    await settle(() => void store.getState().send({ prompt: "And the renewal?" }));

    const [first, second] = runBlocks();
    expect(runBlocks()).toHaveLength(2);
    const firstMessage = within(first!).getByTestId("user-message");
    expect(within(firstMessage).getByText("Term Sheet Conformer")).toBeTruthy();
    expect(within(firstMessage).getByText("Conform this document.")).toBeTruthy();
    expect(within(first!).getByTestId("answer").textContent).toBe("First answer.");
    expect(within(within(second!).getByTestId("user-message")).getByText("And the renewal?")).toBeTruthy();
    expect(within(second!).queryByText("Term Sheet Conformer")).toBeNull();
  });

  it("the user message shows the agent and source chips", async () => {
    const { store } = renderThreadView();
    const sources = [sourceOf(termSheetV3), sourceOf(termSheetV2)];
    await settle(() => void store.getState().send({ prompt: "Conform this document.", agent: conformer, sources }));

    const message = screen.getByTestId("user-message");
    expect(within(message).getByText("Term Sheet Conformer")).toBeTruthy();
    expect(within(message).getByText("Term Sheet v3.pdf")).toBeTruthy();
    expect(within(message).getByText("Term Sheet v2.pdf")).toBeTruthy();
    expect(within(message).getByText("Conform this document.")).toBeTruthy();
    // Not removable once sent.
    expect(within(message).queryAllByRole("button")).toEqual([]);
  });

  it("a blinking caret follows the answer only while it streams", async () => {
    const { store, feed, frames } = renderThreadView();
    await settle(() => void store.getState().send({ prompt: "What is the term?" }));
    await settle(() => feed().push([1, delta("The term is ")]));
    await settle(() => frames.runFrame());

    expect(screen.getByTestId("answer").textContent).toBe("The term is ");
    expect(screen.getByTestId("caret").getAttribute("aria-hidden")).toBe("true");

    await settle(() => feed().push([2, delta("two years.")], [3, completed]));
    expect(screen.getByTestId("answer").textContent).toBe("The term is two years.");
    expect(screen.queryByTestId("caret")).toBeNull();
  });

  it("steps show a spinner while started, then a check; a failed step shows an error icon", async () => {
    const { store, feed } = renderThreadView();
    await settle(() => void store.getState().send({ prompt: "What is the term?" }));
    await settle(() =>
      feed().push(
        [1, step("outline", "Reading the outline", "done")],
        [2, step("read", "Reading clauses", "started")],
        [3, step("search", "Searching", "failed")],
      ),
    );

    let items = within(screen.getByTestId("steps")).getAllByRole("listitem");
    expect(items.map((li) => [li.textContent, li.getAttribute("data-status")])).toEqual([
      ["Reading the outline", "done"],
      ["Reading clauses", "started"],
      ["Searching", "failed"],
    ]);
    expect(within(items[0]!).getByRole("img", { name: t("ask.step.done") })).toBeTruthy();
    expect(within(items[1]!).getByRole("progressbar", { name: t("ask.step.started") })).toBeTruthy();
    expect(within(items[2]!).getByRole("img", { name: t("ask.step.failed") })).toBeTruthy();

    await settle(() => feed().push([4, step("read", "Reading clauses", "done")]));
    items = within(screen.getByTestId("steps")).getAllByRole("listitem");
    expect(items[1]!.getAttribute("data-status")).toBe("done");
    expect(within(items[1]!).getByRole("img", { name: t("ask.step.done") })).toBeTruthy();
    expect(within(items[1]!).queryByRole("progressbar")).toBeNull();
  });

  it("announces Answer ready once per run", async () => {
    const { store, feed } = renderThreadView();
    expect(liveRegion().getAttribute("aria-live")).toBe("polite");
    expect(liveRegion().textContent).toBe("");

    await settle(() => void store.getState().send({ prompt: "What is the term?" }));
    await settle(() => feed("run-1").push([1, delta("The term is two years.")]));
    expect(liveRegion().textContent).toBe("");

    await settle(() => feed("run-1").push([2, completed]));
    expect(liveRegion().textContent).toBe("Answer ready");
    expect(screen.getAllByText("Answer ready")).toHaveLength(1);

    // The next run starts silent, then is announced once in its turn.
    await settle(() => void store.getState().send({ prompt: "And the renewal?" }));
    expect(liveRegion().textContent).toBe("");
    await settle(() => feed("run-2").push([1, completed]));
    expect(liveRegion().textContent).toBe("Answer ready");
    expect(screen.getAllByRole("status")).toHaveLength(1);
  });

  it("a stopped run says so, and the live region announces it", async () => {
    const { store, feed } = renderThreadView();
    await settle(() => void store.getState().send({ prompt: "What is the term?" }));
    await settle(() => feed().push([1, cancelled]));

    expect(within(runBlocks()[0]!).getByText(t("run.cancelled"))).toBeTruthy();
    expect(liveRegion().textContent).toBe(t("run.cancelled"));
  });

  it("a failed run shows the error with its reference, never the server's message", async () => {
    const { store, feed } = renderThreadView();
    await settle(() => void store.getState().send({ prompt: "What is the term?" }));
    await settle(() =>
      feed().push([
        1,
        {
          type: "run.failed",
          error: { code: "provider_error", message: "Server-side detail", correlationId: "corr-42" },
        },
      ]),
    );

    expect(screen.getByText(t("run.failed.provider_error"))).toBeTruthy();
    expect(screen.getByText("Reference: corr-42")).toBeTruthy();
    expect(screen.queryByText("Server-side detail")).toBeNull();
    expect(liveRegion().textContent).toBe("");
  });

  it("a run with hidden instructions shows the banner with the count, also after reopening", async () => {
    const { store, feed } = renderThreadView();
    const started = (runId: string): RunEvent => ({ type: "run.started", runId, provider: "mock" });
    const injection = (detail: string): RunEvent => ({ type: "warning", code: "injection_suspected", detail });
    const injectionWarning = (detail: string) => ({ code: "injection_suspected" as const, detail });
    const banner = (run: HTMLElement) => within(run).queryByTestId("injection-banner");
    const says = (places: string) =>
      `This document contains text that looks like instructions to an AI (${places}). Counsel will ignore it.`;

    await settle(() => void store.getState().send({ prompt: "What is the term?" }));
    await settle(() => feed("run-1").push([1, started("run-1")], [2, injection("3")]));
    const first = runBlocks()[0]!;
    expect(banner(first)?.textContent).toBe(says("3 places"));
    expect(screen.getByRole("group", { name: says("3 places") })).toBe(banner(first));
    // Said once, as it appears.
    expect(liveRegion().textContent).toBe(says("3 places"));
    await settle(() => feed("run-1").push([3, delta("The term is two years.")], [4, completed]));
    expect(liveRegion().textContent).toBe(t("ask.ready"));
    const answer = within(first).getByTestId("answer");
    expect(banner(first)?.compareDocumentPosition(answer)).toBe(Node.DOCUMENT_POSITION_FOLLOWING);
    // It stays: there is nothing to dismiss it with.
    expect(within(banner(first)!).queryByRole("button")).toBeNull();

    await settle(() => void store.getState().send({ prompt: "And the renewal?" }));
    await settle(() => feed("run-2").push([1, started("run-2")], [2, injection("1")], [3, completed]));
    expect(banner(runBlocks()[1]!)?.textContent).toBe(says("1 place"));

    await settle(() =>
      store.getState().open(
        savedThread([
          savedRun({ runId: "run-1", answer: "The term is two years.", warnings: [injectionWarning("2")] }),
          savedRun({
            runId: "run-2",
            warnings: [{ code: "hidden_text", detail: "1" }, injectionWarning("several")],
          }),
          savedRun({ runId: "run-3", warnings: [{ code: "truncated_input", detail: "1" }] }),
          savedRun({ runId: "run-4", warnings: [injectionWarning("4")] }),
        ]),
        [conformer],
      ),
    );
    expect(runBlocks().map((run) => banner(run)?.textContent ?? null)).toEqual([
      says("2 places"),
      says("some places"),
      null,
      says("4 places"),
    ]);
    // A reopened run's banner isn't said.
    expect(liveRegion().textContent).toBe(t("ask.ready"));
  });

  it("a run's suggestions show in its card, after the answer", async () => {
    const { store, feed } = renderThreadView();
    await settle(() => void store.getState().send({ prompt: "What is the term?" }));
    await settle(() => feed("run-1").push([1, delta("The term is two years.")], [2, completed]));
    expect(screen.queryByTestId("suggestions")).toBeNull();

    await settle(() => void store.getState().send({ prompt: "Conform", agent: conformer }));
    await settle(() => feed("run-2").push([1, delta("Two changes.")], [2, suggestionEvent(paymentSuggestion)]));
    const run = runBlocks()[1]!;
    const card = within(run).getByTestId("suggestions");
    expect(within(card).getByText(paymentSuggestion.title)).toBeTruthy();
    expect(within(run).getByTestId("answer").compareDocumentPosition(card)).toBe(Node.DOCUMENT_POSITION_FOLLOWING);
    await settle(() => feed("run-2").push([3, completed]));
  });

  it("the thread takes keyboard focus, so it can be scrolled from the keyboard", () => {
    renderThreadView();
    const thread = screen.getByRole("region", { name: t("thread.label") });
    expect(thread.tabIndex).toBe(0);
    act(() => thread.focus());
    expect(document.activeElement).toBe(thread);
  });

  it("follows new content unless the lawyer scrolled up; a new run scrolls back down", async () => {
    const { store, feed, frames } = renderThreadView();
    const thread = screen.getByRole("region", { name: t("thread.label") });
    let scrollHeight = 1000;
    let scrollTop = 0;
    Object.defineProperty(thread, "scrollHeight", { configurable: true, get: () => scrollHeight });
    Object.defineProperty(thread, "clientHeight", { configurable: true, get: () => 200 });
    Object.defineProperty(thread, "scrollTop", {
      configurable: true,
      get: () => scrollTop,
      set: (value: number) => {
        scrollTop = value;
      },
    });

    await settle(() => void store.getState().send({ prompt: "What is the term?" }));
    expect(scrollTop).toBe(1000);

    scrollHeight = 1400;
    await settle(() => feed().push([1, delta("The term is ")]));
    await settle(() => frames.runFrame());
    expect(scrollTop).toBe(1400);

    // The lawyer scrolls up to reread: new text no longer moves the thread.
    scrollTop = 300;
    fireEvent.scroll(thread);
    scrollHeight = 1600;
    await settle(() => feed().push([2, delta("two years.")]));
    await settle(() => frames.runFrame());
    expect(scrollTop).toBe(300);

    // Back at the bottom, it follows again.
    scrollTop = 1600 - 200;
    fireEvent.scroll(thread);
    scrollHeight = 1700;
    await settle(() => feed().push([3, completed]));
    expect(scrollTop).toBe(1700);

    // Scrolled up, a new run still scrolls down to the lawyer's message.
    scrollTop = 100;
    fireEvent.scroll(thread);
    scrollHeight = 2000;
    await settle(() => void store.getState().send({ prompt: "And the renewal?" }));
    expect(scrollTop).toBe(2000);
  });
});

describe("citations", () => {
  it("a click selects the paragraph; changed text shows a notice", async () => {
    const { feed, doc } = renderApp();
    await settle();
    await ask();

    await settle(() =>
      feed().push(
        [1, citation("c1", "nda-05", "means any non-public")],
        [2, citation("c2", "nda-06", "Representatives")],
        [3, citation("c3", "nda-07", "Obligations")],
        [4, citation("c4", "nda-99", "Invented")],
        [5, citation("c5", "constructor", "Invented")],
        [6, completed],
      ),
    );

    // Chips number paragraphs by their place in the snapshot the run read.
    const first = screen.getByRole("button", { name: "¶ 5" });
    expect(first.getAttribute("data-pid")).toBe("nda-05");
    expect(screen.getByRole("button", { name: "¶ 6" }).getAttribute("data-pid")).toBe("nda-06");
    // A pid that isn't in the snapshot: the chip falls back to the pid.
    expect(screen.getByRole("button", { name: "¶ nda-99" }).getAttribute("data-pid")).toBe("nda-99");
    expect(screen.getByRole("button", { name: "¶ constructor" }).getAttribute("data-pid")).toBe("constructor");

    await settle(() => fireEvent.click(first));
    expect(doc.lastSelected).toEqual({ pid: "nda-05", quote: "means any non-public" });
    expect(screen.queryByText(t("citation.changed"))).toBeNull();

    doc.replaceText("nda-06", "Advisers are bound too.");
    await settle(() => fireEvent.click(screen.getByRole("button", { name: "¶ 6" })));
    expect(screen.getAllByText(t("citation.changed"))).toHaveLength(1);

    doc.deleteParagraph("nda-07");
    await settle(() => fireEvent.click(screen.getByRole("button", { name: "¶ 7" })));
    expect(screen.getAllByText(t("citation.changed"))).toHaveLength(1);
    expect(screen.getByText("Counsel can't find this text in the document now.")).toBeTruthy();

    // Reopened with new paragraph ids: a chip selects its quote where the document has it once.
    doc.renumber();
    await settle(() => fireEvent.click(first));
    expect(doc.lastSelected).toEqual({ pid: "nda-05~r1", quote: "means any non-public" });
    expect(first.getAttribute("aria-describedby")).toBeNull();
  });

  it("a citation that Word fails to select shows office.generic", async () => {
    const doc = createFakeWordDocument(mutualNda);
    vi.spyOn(doc, "selectCitation").mockRejectedValue(new Error("GeneralException"));
    const { feed } = renderApp({ document: doc });
    await settle();
    await ask();
    await settle(() => feed().push([1, citation("c1", "nda-05", "means")], [2, completed]));

    await settle(() => fireEvent.click(screen.getByRole("button", { name: "¶ 5" })));

    expect(screen.getByText(t("office.generic"))).toBeTruthy();
  });
});

describe("App", () => {
  it("empty-state pills fill the composer", async () => {
    renderApp();
    await settle();
    await settle(() => fireEvent.click(screen.getByRole("button", { name: "Summarize key terms" })));
    expect(prompt().value).toBe("Summarize key terms");
    expect(document.activeElement).toBe(prompt());
  });

  it("@ picks an agent from the service's catalog and the run is sent with it", async () => {
    const { api, feed } = renderApp();
    await settle();
    act(() => prompt().focus());
    fireEvent.change(prompt(), { target: { value: "@term" } });
    fireEvent.keyDown(prompt(), { key: "Enter" });
    await settle(() => fireEvent.keyDown(prompt(), { key: "Enter" }));

    expect(api.createRun.mock.calls[0]?.[0]).toMatchObject({
      agentId: "term-sheet-conformer",
      prompt: "Conform this document to the attached term sheet.",
      sourceIds: [],
    });
    expect(within(screen.getByTestId("user-message")).getByText("Term Sheet Conformer")).toBeTruthy();
    await settle(() => feed().push([1, completed]));
  });

  it("Send becomes Stop while a run is active; Stop and Esc cancel it", async () => {
    const { api, feed } = renderApp();
    await settle();
    await ask();
    await settle(() => fireEvent.click(screen.getByRole("button", { name: t("composer.stop") })));
    expect(api.cancelRun).toHaveBeenCalledWith("run-1");

    await settle(() => feed("run-1").push([1, cancelled]));
    expect(screen.queryByRole("button", { name: t("composer.stop") })).toBeNull();

    await ask("Again?");
    await settle(() => fireEvent.keyDown(document.body, { key: "Escape" }));
    expect(api.cancelRun).toHaveBeenLastCalledWith("run-2");
  });

  it("the composer waits for the agent catalog, so an @ typed at once finds its agent", async () => {
    const { api } = fakeService();
    const catalog = deferred<{ agents: AgentInfo[] }>();
    api.getAgents.mockReturnValueOnce(catalog.promise);
    render(
      <FluentProvider theme={webLightTheme}>
        <App host={fakeHost(createFakeWordDocument(mutualNda))} api={api} storage={memoryStore()} />
      </FluentProvider>,
    );
    await settle();
    expect(prompt().readOnly).toBe(true);

    await settle(() => catalog.resolve({ agents: [conformer] }));
    expect(prompt().readOnly).toBe(false);
    act(() => prompt().focus());
    fireEvent.change(prompt(), { target: { value: "@term" } });
    expect(screen.getByRole("listbox", { name: "Agents and documents" })).toBeTruthy();
  });

  it("send passes the agent, sources and matter, then clears the composer", async () => {
    const { api, feed } = fakeService();
    api.getMatters.mockResolvedValue({ matters: [{ id: "northwind", name: "Northwind · Supply MSA" }] });
    api.searchLibrary.mockResolvedValue({ results: libraryDocs });
    const host = {
      ...fakeHost(createFakeWordDocument(northwindMsa)),
      settings: createMemoryDocumentSettings({ "counsel.matter": "northwind" }),
    };
    render(
      <FluentProvider theme={webLightTheme}>
        <App host={host} api={api} storage={memoryStore()} />
      </FluentProvider>,
    );
    await settle();
    act(() => prompt().focus());
    fireEvent.change(prompt(), { target: { value: "@term" } });
    fireEvent.keyDown(prompt(), { key: "Enter" });
    fireEvent.click(screen.getByRole("button", { name: "Add an agent or document" }));
    fireEvent.click(screen.getByRole("option", { name: "Term Sheet v3.pdf" }));
    await settle(() => fireEvent.keyDown(prompt(), { key: "Enter" }));

    expect(api.createRun.mock.calls[0]?.[0]).toMatchObject({
      agentId: "term-sheet-conformer",
      prompt: "Conform this document to the attached term sheet.",
      sourceIds: ["northwind-term-sheet-v3"],
      matterId: "northwind",
    });
    expect(prompt().value).toBe("");
    expect(screen.queryByRole("button", { name: /^Remove / })).toBeNull();
    const message = screen.getByTestId("user-message");
    expect(within(message).getByText("Term Sheet Conformer")).toBeTruthy();
    expect(within(message).getByText("Term Sheet v3.pdf")).toBeTruthy();
    await settle(() => feed().push([1, completed]));
  });

  it("sending records the agent's run", async () => {
    const { api, feed } = fakeService();
    const storage = memoryStore();
    render(
      <FluentProvider theme={webLightTheme}>
        <App host={fakeHost(createFakeWordDocument(mutualNda))} api={api} storage={storage} />
      </FluentProvider>,
    );
    await settle();
    const runsOf = (id: string): unknown => {
      const stored = storage.get("counsel.agents.v1");
      return stored === undefined ? undefined : (JSON.parse(stored) as { usage: Record<string, { runs: number }> }).usage[id]?.runs;
    };

    act(() => prompt().focus());
    fireEvent.change(prompt(), { target: { value: "@term" } });
    fireEvent.keyDown(prompt(), { key: "Enter" });
    await settle(() => fireEvent.keyDown(prompt(), { key: "Enter" }));
    expect(runsOf("term-sheet-conformer")).toBe(1);
    await settle(() => feed("run-1").push([1, completed]));

    // A prompt without an agent counts no agent's run.
    await ask();
    expect(api.createRun).toHaveBeenCalledTimes(2);
    expect(runsOf("term-sheet-conformer")).toBe(1);
  });

  it("the composer doesn't wait for a catalog that fails or is slow", async () => {
    const failing = fakeService();
    failing.api.getAgents.mockRejectedValueOnce(new Error("unreachable"));
    const doc = createFakeWordDocument(mutualNda);
    const view = render(
      <FluentProvider theme={webLightTheme}>
        <App host={fakeHost(doc)} api={failing.api} storage={memoryStore()} />
      </FluentProvider>,
    );
    await settle();
    expect(prompt().readOnly).toBe(false);
    view.unmount();

    vi.useFakeTimers({ toFake: ["setTimeout", "clearTimeout"] });
    try {
      const slow = fakeService();
      slow.api.getAgents.mockReturnValueOnce(new Promise(() => undefined));
      render(
        <FluentProvider theme={webLightTheme}>
          <App host={fakeHost(doc)} api={slow.api} storage={memoryStore()} />
        </FluentProvider>,
      );
      await act(async () => {
        await Promise.resolve();
      });
      expect(prompt().readOnly).toBe(true);
      await act(async () => {
        vi.advanceTimersByTime(AGENTS_WAIT_MS);
        await Promise.resolve();
      });
      expect(prompt().readOnly).toBe(false);
    } finally {
      vi.useRealTimers();
    }
  });

  it("New thread is disabled while a run is active, and empties the thread", async () => {
    const { feed } = renderApp();
    await settle();
    expect(newThread().disabled).toBe(false);

    await ask();
    expect(newThread().disabled).toBe(true);
    await settle(() => feed().push([1, delta("The term is two years.")], [2, completed]));
    expect(newThread().disabled).toBe(false);
    expect(screen.getByTestId("answer").textContent).toBe("The term is two years.");

    await settle(() => fireEvent.click(newThread()));
    expect(runBlocks()).toHaveLength(0);
    expect(screen.getByRole("button", { name: "Summarize key terms" })).toBeTruthy();
    expect(liveRegion().textContent).toBe("");
  });

  it("New thread is disabled while a suggestion is applying", async () => {
    const doc = createFakeWordDocument(northwindMsa);
    const writing = deferred();
    const apply = doc.apply.bind(doc);
    vi.spyOn(doc, "apply").mockImplementation(async (targets) => {
      await writing.promise;
      return apply(targets);
    });
    const { feed } = renderApp({ document: doc });
    await settle();
    await ask("Conform this document.");
    await settle(() => feed().push([1, suggestionEvent(paymentSuggestion)], [2, completed]));
    expect(newThread().disabled).toBe(false);

    await settle(() => fireEvent.click(screen.getByRole("button", { name: "Apply" })));
    expect(screen.getByTestId("suggestion").getAttribute("data-status")).toBe("applying");
    expect(newThread().disabled).toBe(true);

    await settle(() => writing.resolve());
    expect(screen.getByTestId("suggestion").getAttribute("data-status")).toBe("applied");
    expect(newThread().disabled).toBe(false);
  });

  it("the whole document goes with every run; there is no scope control", async () => {
    const doc = createFakeWordDocument(mutualNda);
    doc.setSelection(["nda-05"]);
    const { api } = renderApp({ document: doc });
    await settle();

    expect(screen.queryByRole("radio")).toBeNull();
    await ask();
    expect(api.createRun.mock.calls[0]?.[0].snapshot).toMatchObject({ kind: "word", selectedPids: ["nda-05"] });
  });

  it("unmounting cancels the active run and disposes the store", async () => {
    const { api, view } = renderApp();
    await settle();
    await ask();
    const signal = api.streamEvents.mock.calls[0]?.[1].signal;
    expect(signal?.aborted).toBe(false);

    view.unmount();

    expect(api.cancelRun).toHaveBeenCalledWith("run-1");
    expect(signal?.aborted).toBe(true);
  });

  it("an applied suggestion's status is saved in its thread", async () => {
    const { api, feed } = renderApp({ document: createFakeWordDocument(northwindMsa) });
    await settle();
    await ask("Conform this document.");
    await settle(() => feed().push([1, suggestionEvent(paymentSuggestion)], [2, completed]));
    expect(api.updateSuggestion).not.toHaveBeenCalled();

    await settle(() => fireEvent.click(screen.getByRole("button", { name: "Apply" })));

    expect(screen.getByTestId("suggestion").getAttribute("data-status")).toBe("applied");
    expect(api.updateSuggestion).toHaveBeenCalledTimes(1);
    expect(api.updateSuggestion).toHaveBeenCalledWith(
      THREAD_ID,
      "r-s1",
      expect.objectContaining({ status: "applied", verified: true }),
    );
  });
});

describe("service lost", () => {
  const PAYMENT = "Customer shall pay each invoice within thirty (30) days of receipt.";
  const lost = () => new CounselError({ kind: "network", userMessageKey: "run.failed.generic" });
  const suggestionRow = (title: string) => {
    const found = screen.getAllByTestId("suggestion").find((el) => el.textContent?.includes(title));
    if (found === undefined) throw new Error(`No row ${title}`);
    return found;
  };
  const statusOf = (title: string) => suggestionRow(title).getAttribute("data-status");
  const banner = () => screen.queryByText(t("boot.serviceUnavailable"));
  const retry = () => screen.getByRole<HTMLButtonElement>("button", { name: t("boot.retry") });

  it("keeps the thread: Send waits for Retry, and Apply and Reject this run keep working meanwhile", async () => {
    const doc = createFakeWordDocument(northwindMsa);
    const onReconnect = vi
      .fn<() => Promise<void>>()
      .mockRejectedValueOnce(new Error("still down"))
      .mockResolvedValueOnce(undefined);
    const { api, feed } = renderApp({ document: doc, onReconnect });
    await settle();
    await ask("Conform this document.");
    await settle(() =>
      feed("run-1").push(
        [1, suggestionEvent(paymentSuggestion)],
        [2, suggestionEvent(liabilitySuggestion)],
        [3, completed],
      ),
    );
    await settle(() =>
      fireEvent.click(within(suggestionRow(paymentSuggestion.title)).getByRole("button", { name: "Apply" })),
    );
    expect(statusOf(paymentSuggestion.title)).toBe("applied");
    expect(banner()).toBeNull();

    api.createRun.mockRejectedValueOnce(lost());
    await ask("And the renewal?");

    expect(banner()).toBeTruthy();
    expect(screen.getByText(t("run.serviceLost"))).toBeTruthy();
    expect(runBlocks()).toHaveLength(2);
    expect(statusOf(paymentSuggestion.title)).toBe("applied");
    fireEvent.change(prompt(), { target: { value: "Try again?" } });
    expect(sendButton().disabled).toBe(true);
    await settle(() => fireEvent.keyDown(prompt(), { key: "Enter" }));
    expect(api.createRun).toHaveBeenCalledTimes(2);
    expect(prompt().value).toBe("Try again?");

    // Nothing local needs the service: apply the other suggestion, then reject the run.
    await settle(() =>
      fireEvent.click(within(suggestionRow(liabilitySuggestion.title)).getByRole("button", { name: "Apply" })),
    );
    expect(statusOf(liabilitySuggestion.title)).toBe("applied");
    await settle(() => fireEvent.click(screen.getByRole("button", { name: t("suggestions.rejectRun") })));
    await settle(() =>
      fireEvent.click(within(screen.getByRole("dialog")).getByRole("button", { name: t("reject.confirm") })),
    );
    expect(statusOf(paymentSuggestion.title)).toBe("rejected");
    expect(statusOf(liabilitySuggestion.title)).toBe("rejected");
    expect(doc.paragraphText("nw-payment")).toBe(PAYMENT);
    expect(doc.trackedChanges("nw-payment")).toEqual([]);

    // A Retry that can't reach the service keeps the banner, and Send stays off.
    await settle(() => fireEvent.click(retry()));
    expect(onReconnect).toHaveBeenCalledTimes(1);
    expect(banner()).toBeTruthy();
    expect(sendButton().disabled).toBe(true);

    act(() => retry().focus());
    await settle(() => fireEvent.click(retry()));
    expect(onReconnect).toHaveBeenCalledTimes(2);
    expect(banner()).toBeNull();
    expect(sendButton().disabled).toBe(false);
    expect(document.activeElement).toBe(prompt());
    expect(runBlocks()).toHaveLength(2);
    // Once the service is back, the pane loads its agents, matters and Library documents again (the Library tab's own
    // search, at mount, is the third search).
    expect(api.getAgents).toHaveBeenCalledTimes(2);
    expect(api.getMatters).toHaveBeenCalledTimes(2);
    expect(api.searchLibrary).toHaveBeenCalledTimes(3);
    await settle(() => fireEvent.keyDown(prompt(), { key: "Enter" }));
    expect(api.createRun).toHaveBeenCalledTimes(3);
    expect(runBlocks()).toHaveLength(3);
  });

  it("a status the restarted service refuses shows the banner; Retry sends it", async () => {
    const onReconnect = vi.fn<() => Promise<void>>(() => Promise.resolve());
    const { api, feed } = renderApp({ document: createFakeWordDocument(northwindMsa), onReconnect });
    await settle();
    await ask("Conform this document.");
    await settle(() => feed("run-1").push([1, suggestionEvent(paymentSuggestion)], [2, completed]));
    api.updateSuggestion.mockRejectedValueOnce(
      new CounselError({
        kind: "api",
        userMessageKey: "run.failed.unauthenticated",
        debug: { status: 401, code: "unauthenticated" },
      }),
    );

    await settle(() =>
      fireEvent.click(within(suggestionRow(paymentSuggestion.title)).getByRole("button", { name: "Apply" })),
    );
    expect(statusOf(paymentSuggestion.title)).toBe("applied");
    expect(api.updateSuggestion).toHaveBeenCalledTimes(1);
    expect(banner()).toBeTruthy();
    expect(sendButton().disabled).toBe(true);

    await settle(() => fireEvent.click(retry()));

    expect(onReconnect).toHaveBeenCalledTimes(1);
    expect(banner()).toBeNull();
    expect(api.updateSuggestion).toHaveBeenCalledTimes(2);
    expect(api.updateSuggestion).toHaveBeenLastCalledWith(
      THREAD_ID,
      "r-s1",
      expect.objectContaining({ status: "applied", verified: true }),
    );
  });
});
