import { FluentProvider, webLightTheme } from "@fluentui/react-components";
import {
  createFakeWordDocument,
  mutualNda,
  WriteQueue,
  type Capabilities,
  type FakeWordDocument,
} from "@counsel/office-gateway";
import type { RunEvent } from "@counsel/shared";
import { act, cleanup, fireEvent, render, screen, within } from "@testing-library/react";
import { afterEach, describe, expect, it, vi } from "vitest";
import type { ApiClient, StreamedEvent } from "../src/api/apiClient";
import { App } from "../src/app/App";
import type { HostContext } from "../src/boot/boot";
import { t } from "../src/strings/t";

const caps: Capabilities = {
  host: "word",
  platform: "Mac",
  build: "16.90",
  minimumMet: true,
  word: { getTextOptions: true, highlight: true, annotations: true, positions: false },
};

const completed: RunEvent = { type: "run.completed", stats: { toolCalls: 0, citations: 0, edits: 0, findings: 0 } };
const cancelled: RunEvent = { type: "run.cancelled" };
const delta = (text: string): RunEvent => ({ type: "answer.delta", text });
const citation = (citationId: string, pid: string, quote: string): RunEvent => ({
  type: "citation",
  citationId,
  pid,
  quote,
});
const step = (stepId: string, label: string, status: "started" | "done" | "failed"): RunEvent => ({
  type: "agent.step",
  stepId,
  kind: "tool",
  label,
  status,
});

/** A run's event stream that the test feeds; like the real client, it throws the abort reason once aborted. */
function createFeed() {
  const queue: StreamedEvent[] = [];
  let wake: (() => void) | undefined;
  const notify = () => {
    wake?.();
    wake = undefined;
  };
  return {
    push(...events: [number, RunEvent][]) {
      for (const [id, event] of events) queue.push({ id, event });
      notify();
    },
    async *iterate(signal: AbortSignal): AsyncGenerator<StreamedEvent> {
      signal.addEventListener("abort", notify);
      try {
        for (;;) {
          signal.throwIfAborted();
          const next = queue.shift();
          if (next !== undefined) {
            yield next;
            continue;
          }
          await new Promise<void>((resolve) => {
            wake = resolve;
          });
        }
      } finally {
        signal.removeEventListener("abort", notify);
      }
    },
  };
}

function renderApp(opts: { document?: FakeWordDocument } = {}) {
  const feeds = new Map<string, ReturnType<typeof createFeed>>();
  const feed = (runId = "run-1") => {
    let f = feeds.get(runId);
    if (f === undefined) {
      f = createFeed();
      feeds.set(runId, f);
    }
    return f;
  };
  let runs = 0;
  const api = {
    createRun: vi.fn<ApiClient["createRun"]>(() => Promise.resolve({ runId: `run-${++runs}` })),
    streamEvents: vi.fn<ApiClient["streamEvents"]>((runId, { signal }) => feed(runId).iterate(signal)),
    cancelRun: vi.fn<ApiClient["cancelRun"]>(() => Promise.resolve()),
    getProviders: vi.fn<ApiClient["getProviders"]>(() => Promise.reject(new Error("unused"))),
    getAgents: vi.fn<ApiClient["getAgents"]>(() => Promise.reject(new Error("unused"))),
  } satisfies ApiClient;
  const doc = opts.document ?? createFakeWordDocument(mutualNda);
  const host: HostContext = {
    mode: "fake",
    caps,
    document: doc,
    editor: doc,
    queue: new WriteQueue(),
    theme: "light",
  };
  const view = render(
    <FluentProvider theme={webLightTheme}>
      <App host={host} api={api} />
    </FluentProvider>,
  );
  return { api, feed, doc, view };
}

/** Runs `fn`, then lets every pending promise chain settle, inside `act`. */
async function settle(fn: () => void = () => undefined): Promise<void> {
  await act(async () => {
    fn();
    await new Promise<void>((resolve) => setTimeout(resolve, 0));
  });
}

const prompt = () => screen.getByRole("textbox", { name: t("ask.placeholder") });
const askButton = () => screen.getByRole<HTMLButtonElement>("button", { name: t("ask.submit") });
const stopButton = () => screen.queryByRole("button", { name: t("ask.cancel") });
const liveRegion = () => screen.getByRole("status");

/** Types `question` and presses Enter, then waits until the run is streaming. */
async function ask(question = "What is the term?") {
  fireEvent.change(prompt(), { target: { value: question } });
  await settle(() => fireEvent.keyDown(prompt(), { key: "Enter" }));
}

afterEach(() => {
  cleanup();
});

describe("Ask panel", () => {
  it("Enter submits, Shift+Enter does not", async () => {
    const { api } = renderApp();
    await settle();
    fireEvent.change(prompt(), { target: { value: "What is the term?" } });

    let notPrevented = true;
    await settle(() => {
      notPrevented = fireEvent.keyDown(prompt(), { key: "Enter", shiftKey: true });
    });
    // Shift+Enter keeps its default action: a newline.
    expect(notPrevented).toBe(true);
    expect(api.createRun).not.toHaveBeenCalled();

    await settle(() => {
      notPrevented = fireEvent.keyDown(prompt(), { key: "Enter" });
    });
    expect(notPrevented).toBe(false);
    expect(api.createRun).toHaveBeenCalledTimes(1);
    expect(api.createRun.mock.calls[0]?.[0]).toMatchObject({ prompt: "What is the term?", sourceIds: [] });
  });

  it("Ask disabled while streaming; Stop cancels; Esc cancels", async () => {
    const { api, feed } = renderApp();
    await settle();
    expect(stopButton()).toBeNull();

    await ask();
    expect(askButton().disabled).toBe(true);
    const stop = stopButton();
    expect(stop).not.toBeNull();
    await settle(() => fireEvent.click(stop!));
    expect(api.cancelRun).toHaveBeenCalledWith("run-1");

    await settle(() => feed("run-1").push([1, cancelled]));
    expect(screen.getByText(t("run.cancelled"))).toBeTruthy();
    expect(askButton().disabled).toBe(false);
    expect(stopButton()).toBeNull();

    await ask("Again?");
    expect(askButton().disabled).toBe(true);
    await settle(() => fireEvent.keyDown(prompt(), { key: "Escape" }));
    expect(api.cancelRun).toHaveBeenLastCalledWith("run-2");
  });

  // WebKit (Word on Mac, Safari) fires compositionend before the committing keydown, which then has
  // isComposing false and keyCode 229; other engines report isComposing true.
  const imeKeys = [
    { name: "isComposing", init: { isComposing: true } },
    { name: "keyCode 229", init: { keyCode: 229 } },
  ];

  it.each(imeKeys)("Enter that commits an IME composition ($name) does not submit", async ({ init }) => {
    const { api } = renderApp();
    await settle();
    fireEvent.change(prompt(), { target: { value: "契約の期間は" } });

    let notPrevented = false;
    await settle(() => {
      notPrevented = fireEvent.keyDown(prompt(), { key: "Enter", ...init });
    });

    // The IME keeps the key: no newline suppression, no submit.
    expect(notPrevented).toBe(true);
    expect(api.createRun).not.toHaveBeenCalled();
  });

  it.each(imeKeys)("Escape that cancels an IME composition ($name) does not stop the run", async ({ init }) => {
    const { api } = renderApp();
    await settle();
    await ask();
    expect(stopButton()).not.toBeNull();

    await settle(() => fireEvent.keyDown(prompt(), { key: "Escape", ...init }));

    expect(api.cancelRun).not.toHaveBeenCalled();
    expect(stopButton()).not.toBeNull();
  });

  it("renders answer as text even if it contains <img src=x onerror=alert(1)>", async () => {
    const { feed } = renderApp();
    await settle();
    await ask();

    const markup = "<img src=x onerror=alert(1)>";
    await settle(() => feed().push([1, delta(`See ${markup} here.`)], [2, completed]));

    const answer = screen.getByTestId("answer");
    expect(answer.textContent).toContain(`See ${markup} here.`);
    expect(answer.querySelector("img")).toBeNull();
    expect(document.querySelector("img")).toBeNull();
  });

  it("citation click selects; changed text shows notice", async () => {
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
    expect(screen.getByRole("button", { name: "¶ 7" }).getAttribute("data-pid")).toBe("nda-07");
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
    expect(screen.getAllByText(t("citation.changed"))).toHaveLength(2);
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

  it("failed run shows MessageBar with reference", async () => {
    const { feed } = renderApp();
    await settle();
    await ask();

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
  });

  it("announces Answer ready once on completion", async () => {
    const { feed } = renderApp();
    await settle();
    expect(liveRegion().getAttribute("aria-live")).toBe("polite");

    await ask();
    await settle(() => feed("run-1").push([1, delta("The term is ")]));
    expect(liveRegion().textContent).toBe("");

    await settle(() => feed("run-1").push([2, delta("two years.")], [3, completed]));
    expect(liveRegion().textContent).toBe(t("ask.ready"));
    expect(screen.getAllByText(t("ask.ready"))).toHaveLength(1);

    // The next run starts silent again.
    await ask("Again?");
    expect(liveRegion().textContent).toBe("");
  });

  it("steps show a spinner, a checkmark or an error icon with their label", async () => {
    const { feed } = renderApp();
    await settle();
    await ask();

    await settle(() =>
      feed().push(
        [1, step("outline", "Reading the outline", "done")],
        [2, step("read", "Reading clauses", "started")],
        [3, step("search", "Searching", "failed")],
      ),
    );

    const items = within(screen.getByTestId("steps")).getAllByRole("listitem");
    expect(items.map((li) => [li.textContent, li.getAttribute("data-status")])).toEqual([
      ["Reading the outline", "done"],
      ["Reading clauses", "started"],
      ["Searching", "failed"],
    ]);
    expect(within(items[0]!).getByRole("img", { name: t("ask.step.done") })).toBeTruthy();
    expect(within(items[1]!).getByRole("progressbar", { name: t("ask.step.started") })).toBeTruthy();
    expect(within(items[2]!).getByRole("img", { name: t("ask.step.failed") })).toBeTruthy();
  });

  it("has no scope control: the selection travels in the snapshot", async () => {
    const doc = createFakeWordDocument(mutualNda);
    doc.setSelection(["nda-05"]);
    const { api } = renderApp({ document: doc });
    await settle();

    expect(screen.queryByRole("radio")).toBeNull();
    await ask();
    expect(api.createRun.mock.calls[0]?.[0].snapshot).toMatchObject({ kind: "word", selectedPids: ["nda-05"] });
  });
});

describe("PaneHeader in the app", () => {
  it("shows the app title; New thread is disabled while a run is active", async () => {
    const { feed } = renderApp();
    await settle();
    const newThread = () => screen.getByRole<HTMLButtonElement>("button", { name: t("thread.new") });

    expect(screen.getByRole("heading", { name: t("app.title") })).toBeTruthy();
    expect(newThread().disabled).toBe(false);

    await ask();
    expect(newThread().disabled).toBe(true);

    await settle(() => feed().push([1, completed]));
    expect(newThread().disabled).toBe(false);
  });

  it("New thread empties the thread", async () => {
    const { feed } = renderApp();
    await settle();
    await ask();
    await settle(() => feed().push([1, delta("The term is two years.")], [2, completed]));
    expect(screen.getByTestId("answer").textContent).toContain("The term is two years.");

    await settle(() => fireEvent.click(screen.getByRole("button", { name: t("thread.new") })));

    expect(screen.queryByText("The term is two years.")).toBeNull();
    expect(liveRegion().textContent).toBe("");
  });
});

describe("App", () => {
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
});
