import { FluentProvider, webLightTheme } from "@fluentui/react-components";
import {
  CounselError,
  createFakeWordDocument,
  createMemoryDocumentSettings,
  northwindMsa,
} from "@counsel/office-gateway";
import type { ThreadSummary } from "@counsel/shared";
import { act, cleanup, fireEvent, render, screen, within } from "@testing-library/react";
import { afterEach, describe, expect, test, vi } from "vitest";
import { App } from "../src/app/App";
import { HistoryPanel, type HistoryPanelProps } from "../src/features/history/HistoryPanel";
import { t } from "../src/strings/t";
import { DOC_KEY_SETTING } from "../src/thread/docKey";
import {
  askingStep,
  completed,
  conformer,
  delta,
  fakeHost,
  fakeService,
  memoryStore,
  questionEvent,
  savedRun,
  savedThread,
  THREAD_ID,
} from "./threadHarness";

const DOC_KEY = "doc-key-1";
const NOW = new Date(2026, 11, 6, 12, 0);
/** A local time on a day in 2026, as the service saves it. */
const at = (month: number, day: number, hour: number, minute = 0) => new Date(2026, month, day, hour, minute).toISOString();
const BUSY = "Finish the current run first.";
const DELETE_BODY =
  "It leaves Counsel's history. Changes you applied stay in the document as tracked changes, and Counsel can no " +
  "longer reject them for you.";

/** The nth made-up saved thread id. */
const threadId = (n: number) => `00000000-0000-4000-8000-${String(n).padStart(12, "0")}`;

/** A saved thread as History lists it: of this document unless `docKey` says otherwise, with `runs` runs. */
function summary(
  id: string,
  init: { title: string; updatedAt: string; docKey?: string; runs?: number },
): ThreadSummary {
  return {
    id,
    docKey: init.docKey ?? DOC_KEY,
    title: init.title,
    createdAt: "2026-11-01T09:00:00.000Z",
    updatedAt: init.updatedAt,
    runs: Array.from({ length: init.runs ?? 1 }, (_, index) => ({
      runId: `run-${index + 1}`,
      agentId: conformer.id,
      startedAt: "2026-11-01T09:00:00.000Z",
      status: "completed" as const,
    })),
  };
}

/** Runs `fn`, then lets every pending promise chain settle, inside `act`. */
async function settle(fn: () => void = () => undefined): Promise<void> {
  await act(async () => {
    fn();
    await new Promise<void>((resolve) => setTimeout(resolve, 0));
  });
}

/** The panel alone, on a fake service listing `threads`. */
async function renderPanel(threads: ThreadSummary[], props: Partial<HistoryPanelProps> = {}) {
  const { api } = fakeService();
  api.listThreads.mockResolvedValue({ threads });
  const handlers = {
    onOpen: vi.fn<HistoryPanelProps["onOpen"]>(),
    onDeleted: vi.fn<HistoryPanelProps["onDeleted"]>(),
    onClose: vi.fn<HistoryPanelProps["onClose"]>(),
  };
  render(
    <FluentProvider theme={webLightTheme}>
      <HistoryPanel
        api={api}
        docKey={DOC_KEY}
        currentThreadId={undefined}
        canOpen
        now={() => NOW}
        {...handlers}
        {...props}
      />
    </FluentProvider>,
  );
  await settle();
  return { api, ...handlers };
}

/** The pane on a fake service and the Northwind MSA, whose settings hold `settings`. */
async function renderApp(
  settings: Record<string, string> = { [DOC_KEY_SETTING]: DOC_KEY },
  onReconnect?: () => Promise<void>,
) {
  const { api, feed } = fakeService();
  const host = { ...fakeHost(createFakeWordDocument(northwindMsa)), settings: createMemoryDocumentSettings(settings) };
  render(
    <FluentProvider theme={webLightTheme}>
      <App host={host} api={api} storage={memoryStore()} onReconnect={onReconnect} />
    </FluentProvider>,
  );
  await settle();
  return { api, feed, host };
}

const historyButton = () => screen.getByRole<HTMLButtonElement>("button", { name: t("history.title") });
const historyHeading = () => screen.queryByRole("heading", { name: t("history.title") });
const prompt = () => screen.queryByRole<HTMLTextAreaElement>("textbox", { name: t("composer.label") });
const list = (name: string) => screen.getByRole("list", { name });
const rows = (name: string) => within(list(name)).getAllByRole("listitem");
/** A row's first button is its title, which opens it. */
const openButton = (title: string) => {
  const found = screen.getAllByRole("listitem").find((row) => within(row).getAllByRole("button")[0]?.textContent === title);
  const button = found === undefined ? undefined : within(found).getAllByRole("button")[0];
  if (button === undefined) throw new Error(`No thread ${title}`);
  return button;
};
const deleteButton = (title: string) => screen.getByRole("button", { name: `Delete ${title}` });
const dialog = () => screen.queryByRole("dialog");
/** The text of the element(s) that describe `el`. */
const descriptionOf = (el: HTMLElement) =>
  (el.getAttribute("aria-describedby") ?? "")
    .split(" ")
    .map((id) => document.getElementById(id)?.textContent ?? "")
    .join(" ")
    .trim();

/** Types `text` in the composer and sends it, then waits until the run is streaming. */
async function ask(text = "What is the term?") {
  const box = prompt();
  if (box === null) throw new Error("The composer isn't shown");
  fireEvent.change(box, { target: { value: text } });
  await settle(() => fireEvent.keyDown(box, { key: "Enter" }));
}

afterEach(() => {
  cleanup();
  vi.restoreAllMocks();
});

describe("History", () => {
  test("lists this document's threads first, then recent ones", async () => {
    const older = Array.from({ length: 21 }, (_, index) =>
      summary(threadId(10 + index), {
        title: `Older thread ${index + 1}`,
        docKey: "another-document",
        updatedAt: at(10, 28 - index, 9),
      }),
    );
    const threads = [
      summary(threadId(1), { title: "What is the term?", updatedAt: at(11, 6, 10) }),
      ...older,
      summary(threadId(2), { title: "NDA review", docKey: "another-document", updatedAt: at(11, 5, 9) }),
      summary(threadId(3), { title: "Term Sheet Conformer", updatedAt: at(11, 6, 11, 55), runs: 2 }),
    ];
    const { api } = await renderPanel(threads);

    // This document's threads, and every document's.
    expect(api.listThreads.mock.calls).toEqual([[{ docKey: DOC_KEY }], []]);
    expect(screen.getAllByRole("heading", { level: 3 }).map((h) => h.textContent)).toEqual([
      "This document",
      "Recent",
    ]);
    expect(rows("This document").map((row) => row.textContent)).toEqual([
      "Term Sheet Conformer2 runs · 5 minutes ago",
      "What is the term?1 run · 2 hours ago",
    ]);
    const recent = rows("Recent");
    expect(recent).toHaveLength(20);
    expect(recent[0]?.textContent).toBe("NDA review1 run · yesterday");
    expect(recent[1]?.textContent).toContain("Older thread 1");
    expect(recent[19]?.textContent).toContain("Older thread 19");
    expect(screen.queryByText("Older thread 20")).toBeNull();
    cleanup();

    // Without the document's key, every thread is recent.
    const unkeyed = await renderPanel(threads, { docKey: undefined });
    expect(unkeyed.api.listThreads.mock.calls).toEqual([[]]);
    expect(screen.queryByRole("list", { name: "This document" })).toBeNull();
    expect(rows("Recent").map((row) => within(row).getAllByRole("button")[0]?.textContent).slice(0, 3)).toEqual([
      "Term Sheet Conformer",
      "What is the term?",
      "NDA review",
    ]);
  });

  test("this document's threads show however many newer threads other documents have", async () => {
    // The service lists at most the 100 most recently updated threads, filtered or not.
    const others = Array.from({ length: 100 }, (_, index) =>
      summary(threadId(100 + index), {
        title: `Other thread ${index + 1}`,
        docKey: "another-document",
        updatedAt: at(11, 6, 11, 59 - index),
      }),
    );
    const mine = summary(threadId(1), { title: "Term Sheet Conformer", updatedAt: at(9, 1, 9) });
    const { api } = fakeService();
    api.listThreads.mockImplementation((filter) =>
      Promise.resolve({ threads: filter?.docKey === DOC_KEY ? [mine] : others }),
    );
    render(
      <FluentProvider theme={webLightTheme}>
        <HistoryPanel
          api={api}
          docKey={DOC_KEY}
          currentThreadId={undefined}
          canOpen
          now={() => NOW}
          onOpen={vi.fn()}
          onDeleted={vi.fn()}
          onClose={vi.fn()}
        />
      </FluentProvider>,
    );
    await settle();

    expect(rows("This document").map((row) => within(row).getAllByRole("button")[0]?.textContent)).toEqual([
      "Term Sheet Conformer",
    ]);
    expect(rows("Recent")).toHaveLength(20);
    expect(rows("Recent")[0]?.textContent).toContain("Other thread 1");
  });

  test("either list failing to load shows the failure", async () => {
    const { api } = await renderPanel([]);
    expect(screen.getByText(t("history.empty"))).toBeTruthy();
    cleanup();

    for (const failing of [{ docKey: DOC_KEY }, undefined]) {
      api.listThreads.mockImplementation((filter) =>
        filter?.docKey === failing?.docKey
          ? Promise.reject(new Error("unreachable"))
          : Promise.resolve({ threads: [] }),
      );
      await renderPanel([], { api });
      expect(screen.getByText(t("history.failed"))).toBeTruthy();
      expect(screen.queryByText(t("history.empty"))).toBeNull();
      cleanup();
    }
  });

  test("opening a thread restores it and closes History", async () => {
    // The document never ran an agent: its thread from another document is under Recent.
    const { api, feed, host } = await renderApp({});
    api.listThreads.mockResolvedValue({
      threads: [summary(THREAD_ID, { title: "Term Sheet Conformer", updatedAt: "2026-12-01T10:05:00.000Z" })],
    });
    api.getThread.mockResolvedValue(
      savedThread([savedRun({ answer: "Payment is due within thirty days." })]),
    );

    await settle(() => fireEvent.click(historyButton()));
    expect(historyButton().getAttribute("aria-expanded")).toBe("true");
    expect(document.activeElement).toBe(historyHeading());
    expect(prompt()).toBeNull();
    expect(host.settings.get(DOC_KEY_SETTING)).toBeUndefined();
    expect(rows("Recent")).toHaveLength(1);

    await settle(() => fireEvent.click(openButton("Term Sheet Conformer")));

    expect(api.getThread).toHaveBeenCalledWith(THREAD_ID);
    expect(historyHeading()).toBeNull();
    expect(historyButton().getAttribute("aria-expanded")).toBe("false");
    expect(screen.getByRole("heading", { name: "Term Sheet Conformer" })).toBeTruthy();
    expect(screen.getByText(conformer.starterPrompt)).toBeTruthy();
    expect(screen.getByTestId("answer").textContent).toBe("Payment is due within thirty days.");
    expect(document.activeElement).toBe(prompt());

    // The open thread's row just closes History.
    await settle(() => fireEvent.click(historyButton()));
    expect(api.listThreads).toHaveBeenCalledTimes(2);
    await settle(() => fireEvent.click(openButton("Term Sheet Conformer")));
    expect(historyHeading()).toBeNull();
    expect(api.getThread).toHaveBeenCalledTimes(1);

    // The next run continues it.
    await ask("And the renewal?");
    expect(api.createRun.mock.calls[0]?.[0]).toMatchObject({ threadId: THREAD_ID, prompt: "And the renewal?" });
    await settle(() => feed().push([1, completed]));
  });

  test("open is disabled while a run is active, with the reason", async () => {
    const other = threadId(1);
    const { api, feed } = await renderApp();
    api.listThreads.mockResolvedValue({
      threads: [
        summary(THREAD_ID, { title: "What is the term?", updatedAt: "2026-12-06T11:00:00.000Z" }),
        summary(other, { title: "Earlier review", updatedAt: "2026-12-05T11:00:00.000Z" }),
      ],
    });
    await ask();
    await settle(() => fireEvent.click(historyButton()));

    const open = openButton("Earlier review");
    expect(open.getAttribute("aria-disabled")).toBe("true");
    expect(descriptionOf(open)).toBe(BUSY);
    await settle(() => fireEvent.click(open));
    expect(api.getThread).not.toHaveBeenCalled();
    // The open thread can't be deleted meanwhile either; another can.
    expect(deleteButton("What is the term?").getAttribute("aria-disabled")).toBe("true");
    expect(descriptionOf(deleteButton("What is the term?"))).toBe(BUSY);
    expect(deleteButton("Earlier review").getAttribute("aria-disabled")).toBeNull();

    await settle(() => feed().push([1, delta("Two years.")], [2, completed]));
    expect(openButton("Earlier review").getAttribute("aria-disabled")).toBeNull();
    expect(deleteButton("What is the term?").getAttribute("aria-disabled")).toBeNull();
  });

  test("delete asks first and says applied changes stay", async () => {
    const first = threadId(1);
    const second = threadId(2);
    const { api, onDeleted } = await renderPanel([
      summary(first, { title: "Term Sheet Conformer", updatedAt: "2026-12-06T11:00:00.000Z" }),
      summary(second, { title: "What is the term?", updatedAt: "2026-12-05T11:00:00.000Z" }),
    ]);

    await settle(() => fireEvent.click(deleteButton("Term Sheet Conformer")));
    const asking = within(screen.getByRole("dialog"));
    expect(asking.getByRole("heading", { name: "Delete this thread?" })).toBeTruthy();
    expect(asking.getByText(DELETE_BODY)).toBeTruthy();
    await settle(() => fireEvent.click(asking.getByRole("button", { name: "Cancel" })));
    expect(dialog()).toBeNull();
    expect(api.deleteThread).not.toHaveBeenCalled();
    expect(rows("This document")).toHaveLength(2);

    await settle(() => fireEvent.click(deleteButton("Term Sheet Conformer")));
    await settle(() =>
      fireEvent.click(within(screen.getByRole("dialog")).getByRole("button", { name: "Delete" })),
    );

    expect(api.deleteThread).toHaveBeenCalledWith(first);
    expect(dialog()).toBeNull();
    expect(screen.queryByText("Term Sheet Conformer")).toBeNull();
    expect(rows("This document")).toHaveLength(1);
    expect(onDeleted).toHaveBeenCalledWith(first);
    // Focus moves on to the next thread rather than falling to the page.
    expect(document.activeElement).toBe(openButton("What is the term?"));
  });

  test("a failed delete says so and keeps the thread; one already gone is removed", async () => {
    const { api, onDeleted } = await renderPanel([
      summary(threadId(1), { title: "Term Sheet Conformer", updatedAt: "2026-12-06T11:00:00.000Z" }),
    ]);
    api.deleteThread
      .mockRejectedValueOnce(new CounselError({ kind: "network", userMessageKey: "run.failed.unavailable" }))
      .mockRejectedValueOnce(
        new CounselError({
          kind: "api",
          userMessageKey: "run.failed.thread_not_found",
          debug: { status: 404, code: "thread_not_found" },
        }),
      );
    const confirm = async () => {
      await settle(() => fireEvent.click(deleteButton("Term Sheet Conformer")));
      await settle(() =>
        fireEvent.click(within(screen.getByRole("dialog")).getByRole("button", { name: "Delete" })),
      );
    };

    await confirm();
    expect(dialog()).toBeNull();
    expect(screen.getByText(t("history.deleteFailed"))).toBeTruthy();
    expect(rows("This document")).toHaveLength(1);
    expect(onDeleted).not.toHaveBeenCalled();

    await confirm();
    expect(screen.queryByText(t("history.deleteFailed"))).toBeNull();
    expect(screen.getByText(t("history.empty"))).toBeTruthy();
    expect(onDeleted).toHaveBeenCalledTimes(1);
    expect(document.activeElement).toBe(historyHeading());
  });

  test("deleting the open thread starts a new one", async () => {
    const { api, feed } = await renderApp();
    api.listThreads.mockResolvedValue({
      threads: [summary(THREAD_ID, { title: "What is the term?", updatedAt: "2026-12-06T11:00:00.000Z" })],
    });
    await ask();
    await settle(() => feed("run-1").push([1, delta("Two years.")], [2, completed]));
    await settle(() => fireEvent.click(historyButton()));

    await settle(() => fireEvent.click(deleteButton("What is the term?")));
    await settle(() =>
      fireEvent.click(within(screen.getByRole("dialog")).getByRole("button", { name: "Delete" })),
    );
    expect(api.deleteThread).toHaveBeenCalledWith(THREAD_ID);
    expect(screen.getByText(t("history.empty"))).toBeTruthy();

    await settle(() => fireEvent.click(screen.getByRole("button", { name: t("history.back") })));
    expect(screen.queryAllByTestId("run")).toHaveLength(0);
    expect(screen.queryByRole("heading", { name: "What is the term?" })).toBeNull();
    expect(screen.getByRole("button", { name: "Summarize key terms" })).toBeTruthy();

    await ask("A new question");
    const [, second] = api.createRun.mock.calls;
    expect(second?.[0]).toMatchObject({ docKey: DOC_KEY, prompt: "A new question" });
    expect(second?.[0]).not.toHaveProperty("threadId");
    await settle(() => feed("run-2").push([1, completed]));
  });

  test("a failed load says so and Retry loads again", async () => {
    const { api } = fakeService();
    let failLoad!: (error: unknown) => void;
    api.listThreads
      .mockReturnValueOnce(
        new Promise((_, reject) => {
          failLoad = reject;
        }),
      )
      .mockResolvedValueOnce({ threads: [] });
    render(
      <FluentProvider theme={webLightTheme}>
        <HistoryPanel
          api={api}
          docKey={DOC_KEY}
          currentThreadId={undefined}
          canOpen
          onOpen={vi.fn()}
          onDeleted={vi.fn()}
          onClose={vi.fn()}
        />
      </FluentProvider>,
    );
    expect(screen.getByRole("progressbar", { name: t("history.loading") })).toBeTruthy();

    await settle(() => failLoad(new Error("unreachable")));
    expect(screen.queryByRole("progressbar")).toBeNull();
    expect(screen.getByText(t("history.failed"))).toBeTruthy();

    await settle(() => fireEvent.click(screen.getByRole("button", { name: t("boot.retry") })));
    // Both lists, each time.
    expect(api.listThreads).toHaveBeenCalledTimes(4);
    expect(screen.queryByText(t("history.failed"))).toBeNull();
    expect(screen.getByText(t("history.empty"))).toBeTruthy();
  });

  test("Retry after a load found the service gone reconnects first, as the thread's Retry does", async () => {
    const onReconnect = vi.fn<() => Promise<void>>(() => Promise.resolve());
    const { api } = await renderApp(undefined, onReconnect);
    const lost = new CounselError({ kind: "network", userMessageKey: "run.failed.unavailable" });
    api.listThreads.mockRejectedValue(lost);
    await settle(() => fireEvent.click(historyButton()));
    expect(screen.getByText(t("history.failed"))).toBeTruthy();
    expect(api.getAgents).toHaveBeenCalledTimes(1);

    api.listThreads.mockResolvedValue({
      threads: [summary(threadId(1), { title: "Term Sheet Conformer", updatedAt: "2026-12-06T11:00:00.000Z" })],
    });
    await settle(() => fireEvent.click(screen.getByRole("button", { name: t("boot.retry") })));

    expect(onReconnect).toHaveBeenCalledTimes(1);
    expect(screen.queryByText(t("history.failed"))).toBeNull();
    expect(rows("This document")).toHaveLength(1);
    // As after the thread's Retry, the pane loads its catalogs again.
    expect(api.getAgents).toHaveBeenCalledTimes(2);
  });

  test("Esc closes History without stopping a run", async () => {
    const { api, feed } = await renderApp();
    await ask();
    await settle(() => fireEvent.click(historyButton()));
    expect(historyHeading()).toBeTruthy();

    await settle(() => fireEvent.keyDown(document.activeElement ?? document.body, { key: "Escape" }));

    expect(historyHeading()).toBeNull();
    expect(api.cancelRun).not.toHaveBeenCalled();
    expect(document.activeElement).toBe(historyButton());
    expect(screen.getByRole("button", { name: t("composer.stop") })).toBeTruthy();
    await settle(() => feed().push([1, completed]));
  });

  test("a question that arrives while History is open is announced", async () => {
    const { feed } = await renderApp();
    const announcer = screen.getByTestId("question-announcer");
    await ask("Conform this MSA");
    await settle(() => fireEvent.click(historyButton()));

    await settle(() => feed().push([1, askingStep(1)], [2, questionEvent("q1")]));
    expect(announcer.textContent).toBe(t("tabs.questionAnnouncement"));

    await settle(() => fireEvent.click(screen.getByRole("button", { name: t("history.back") })));
    expect(screen.getByTestId("question-card")).toBeTruthy();
    expect(announcer.textContent).toBe("");
  });

  test("History opens on Threads from another tab, and New thread closes it", async () => {
    const { api } = await renderApp();
    await settle(() => fireEvent.click(screen.getByRole("tab", { name: t("tabs.agents") })));

    await settle(() => fireEvent.click(historyButton()));
    expect(screen.getByRole("tab", { name: t("tabs.threads") }).getAttribute("aria-selected")).toBe("true");
    expect(historyHeading()).toBeTruthy();
    expect(api.listThreads.mock.calls).toEqual([[{ docKey: DOC_KEY }], []]);

    await settle(() => fireEvent.click(screen.getByRole("button", { name: t("thread.new") })));
    expect(historyHeading()).toBeNull();
    expect(prompt()).toBeTruthy();
  });
});
