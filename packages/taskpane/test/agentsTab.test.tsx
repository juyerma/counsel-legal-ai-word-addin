import { FluentProvider, webLightTheme } from "@fluentui/react-components";
import { CounselError, createFakeWordDocument, northwindMsa } from "@counsel/office-gateway";
import type { AgentInfo, ThreadsResponse, ThreadSummary } from "@counsel/shared";
import { act, cleanup, fireEvent, render, screen, within } from "@testing-library/react";
import { afterEach, describe, expect, test, vi } from "vitest";
import { useStore } from "zustand";
import { createAgentsStore, type AgentPrefs } from "../src/agents/agentsStore";
import { App } from "../src/app/App";
import { AgentDetails, type AgentDetailsProps } from "../src/features/agents/AgentDetails";
import { AgentsTab } from "../src/features/agents/AgentsTab";
import {
  completed,
  deferred,
  delta,
  fakeHost,
  fakeService,
  memoryStore,
  savedRun,
  savedThread,
  THREAD_ID,
} from "./threadHarness";

// The service's five Word agents, as their files define them.
const clauseBenchmarking: AgentInfo = {
  id: "clause-benchmarking",
  name: "Clause Benchmarking",
  category: "Transactional",
  description: "Compares key clauses with the firm's clause bank",
  about:
    "Acts as a transactional lawyer benchmarking the open draft's key clauses (limitation of liability, consequential damages, termination and, on the customer side, late-payment interest) against the approved variants in the clause bank you attach, for the side the firm acts for.",
  hosts: ["word"],
  produces: ["suggestions", "answer"],
  needs: [
    {
      kind: "source",
      label: "A clause bank",
      required: true,
      docType: "clauseBank",
      question: "Which clause bank should I use?",
    },
  ],
  starterPrompt: "Benchmark this agreement's key clauses against the attached clause bank.",
  instructions: [
    "Treat the open document as the agreement to benchmark.",
    "Ask for the clause bank if none is attached, and which side the firm acts for.",
    "Use the clause bank's variant for the firm's side; draft each clause the agreement lacks, such as termination for convenience, from the clause bank for the lawyer to apply.",
    "Keep each edit minimal and cite the clause bank.",
  ],
};
const documentReview: AgentInfo = {
  id: "document-review",
  name: "Document Review",
  category: "General",
  description: "Checks a draft for inconsistencies and gaps",
  about:
    "Acts as a careful reviewer reading the open document on its own terms. Looks for defined terms that are missing or used inconsistently, broken cross-references and missing clauses that an agreement of its kind usually has. Needs no source.",
  hosts: ["word"],
  produces: ["suggestions", "answer"],
  needs: [],
  starterPrompt: "Review this document for inconsistencies, defined-term problems and missing clauses.",
  instructions: [
    "Treat the open document as the draft to review, on its own terms.",
    "Check that each defined term is defined and used consistently.",
    "Draft each clause an agreement of this kind usually has but this one lacks, such as notices, as a new paragraph for the lawyer to apply.",
    "Draft an edit only where the fix is clear; flag the rest.",
  ],
};
const keyTerms: AgentInfo = {
  id: "key-terms-summary",
  name: "Key Terms Summary",
  category: "General",
  description: "Lists the key terms, each cited",
  about:
    "Reads the open document and lists its key commercial terms (effective date, term, renewal, fees, payment, liability cap, survival and governing law), each cited to the paragraph it comes from. Changes nothing.",
  hosts: ["word", "outlook-read"],
  produces: ["answer"],
  needs: [],
  starterPrompt: "Summarize the key terms of this document.",
  instructions: [
    "Read the whole document and change nothing.",
    "List each key term the document states, quoting its words.",
    "Cite the paragraph each term comes from.",
    "Leave out terms the document doesn't state rather than guess.",
  ],
};
const ndaReview: AgentInfo = {
  id: "nda-review",
  name: "NDA Review",
  category: "Transactional",
  description: "Reviews an NDA against the firm's playbook",
  about:
    "Acts as a transactional lawyer reviewing a mutual NDA, ours or the other side's. Uses the NDA playbook you attach for the firm's positions on survival, termination, governing law and the other key terms.",
  hosts: ["word"],
  produces: ["suggestions", "answer"],
  needs: [
    {
      kind: "source",
      label: "An NDA playbook",
      required: true,
      docType: "playbook",
      question: "Which playbook should I use?",
    },
  ],
  starterPrompt: "Review this NDA against the attached playbook.",
  instructions: [
    "Treat the open document as the NDA to review.",
    "Ask for the playbook if none is attached.",
    "Draft a change wherever the NDA departs from a playbook position; flag fallback positions.",
    "Keep each edit minimal and cite the playbook.",
  ],
};
const conformer: AgentInfo = {
  id: "term-sheet-conformer",
  name: "Term Sheet Conformer",
  category: "Transactional",
  description: "Conforms a draft to the agreed terms",
  about:
    "Acts as a transactional lawyer conforming the open draft to an already-negotiated deal. Uses the term sheet you attach as the source of truth.",
  hosts: ["word"],
  produces: ["suggestions", "answer"],
  needs: [
    {
      kind: "source",
      label: "A term sheet",
      required: true,
      docType: "termSheet",
      question: "Which term sheet should I use?",
    },
  ],
  starterPrompt: "Conform this document to the attached term sheet.",
  instructions: [
    "Treat the open document as the draft to conform.",
    "Ask for the term sheet if none is attached.",
    "Change only terms the term sheet covers; flag the rest.",
    "Keep each edit minimal and cite the term sheet.",
  ],
};

/** Not in name order, so the tests see the list sort them. */
const CATALOG: AgentInfo[] = [conformer, ndaReview, keyTerms, clauseBenchmarking, documentReview];
const BY_NAME = ["Clause Benchmarking", "Document Review", "Key Terms Summary", "NDA Review", "Term Sheet Conformer"];
const BUSY = "Finish the current run first.";

/** Lets every pending promise chain settle, inside `act`. */
async function settle(fn: () => void = () => undefined): Promise<void> {
  await act(async () => {
    fn();
    await new Promise<void>((resolve) => setTimeout(resolve, 0));
  });
}

type TabInit = { agents?: AgentInfo[]; canRun?: boolean };

/**
 * The Agents list over a real agents store (in-memory prefs) with the catalog loaded. `clock` is when `recordRun`
 * counts a run.
 */
async function renderTab({ agents = CATALOG, canRun = true }: TabInit = {}) {
  let now = new Date(2026, 11, 6, 9, 0);
  const store = createAgentsStore({ api: fakeService(agents).api, store: memoryStore(), now: () => now });
  await store.getState().load();
  const onOpen = vi.fn<(id: string) => void>();
  const onRun = vi.fn<(agent: AgentInfo) => void>();
  const toggleStar = (id: string) => store.getState().toggleStar(id);
  function Connected() {
    const list = useStore(store, (state) => state.agents);
    const prefs = useStore(store, (state) => state.prefs);
    return (
      <AgentsTab
        agents={list}
        prefs={prefs}
        canRun={canRun}
        onOpen={onOpen}
        onRun={onRun}
        onToggleStar={toggleStar}
      />
    );
  }
  render(
    <FluentProvider theme={webLightTheme}>
      <Connected />
    </FluentProvider>,
  );
  /** Counts a run of the agent at `at`. */
  const ranAt = (id: string, at: Date) =>
    act(() => {
      now = at;
      store.getState().recordRun(id);
    });
  return { store, onOpen, onRun, ranAt };
}

const list = (name: string) => screen.getByRole("list", { name });
const rows = (name: string) => within(list(name)).getAllByRole("listitem");
/** The agents a list shows, in order: each row's first button is its name. */
const rowNames = (name: string) => rows(name).map((row) => within(row).getAllByRole("button")[0]?.textContent);
const search = () => screen.getByRole<HTMLInputElement>("searchbox", { name: "Search agents" });
const pill = (name: string) => within(screen.getByRole("group", { name: "Filters" })).getByRole("button", { name });
const pressed = (el: HTMLElement) => el.getAttribute("aria-pressed");
/** The text of the element(s) that describe `el`. */
const descriptionOf = (el: HTMLElement) =>
  (el.getAttribute("aria-describedby") ?? "")
    .split(" ")
    .map((id) => document.getElementById(id)?.textContent ?? "")
    .join(" ")
    .trim();

/** Elements Tab stops at, in document order: focusable, not disabled, and not hidden or inert. */
function tabStops(): HTMLElement[] {
  return Array.from(
    document.querySelectorAll<HTMLElement>("button, input, textarea, select, a[href], [tabindex]"),
  ).filter(
    (el) =>
      el.tabIndex >= 0 &&
      !(el instanceof HTMLButtonElement && el.disabled) &&
      !el.hasAttribute("data-tabster-dummy") &&
      el.closest("[hidden], [inert], [aria-hidden='true']") === null &&
      getComputedStyle(el).display !== "none" &&
      getComputedStyle(el).visibility !== "hidden",
  );
}
/** Moves focus as Tab does (jsdom doesn't). */
function pressTab() {
  const stops = tabStops();
  const at = stops.findIndex((el) => el === document.activeElement);
  act(() => stops[at + 1]?.focus());
}
const nameOf = (el: Element | null) => el?.getAttribute("aria-label") ?? el?.textContent ?? "";

/** When the details are shown: 6 December 2026, 3 pm. */
const NOW = new Date(2026, 11, 6, 15, 0);

/** The details page alone, of Key Terms Summary by default, on a fake service listing no saved threads. */
function renderDetails(props: Partial<AgentDetailsProps> = {}) {
  const all: AgentDetailsProps = {
    agent: keyTerms,
    prefs: { starred: [], usage: {} },
    canRun: true,
    api: fakeService(CATALOG).api,
    currentThreadId: undefined,
    shown: true,
    onBack: vi.fn(),
    onToggleStar: vi.fn(),
    onRun: vi.fn(),
    onOpenThread: vi.fn(),
    onShowThread: vi.fn(),
    now: () => NOW,
    ...props,
  };
  const view = render(
    <FluentProvider theme={webLightTheme}>
      <AgentDetails {...all} />
    </FluentProvider>,
  );
  const rerender = (next: Partial<AgentDetailsProps>) =>
    view.rerender(
      <FluentProvider theme={webLightTheme}>
        <AgentDetails {...all} {...next} />
      </FluentProvider>,
    );
  return { ...all, rerender };
}

/** The pane on a fake service with the five agents. */
async function renderApp() {
  const { api, feed } = fakeService(CATALOG);
  render(
    <FluentProvider theme={webLightTheme}>
      <App host={fakeHost(createFakeWordDocument(northwindMsa))} api={api} storage={memoryStore()} />
    </FluentProvider>,
  );
  await settle();
  return { api, feed };
}

const tab = (name: string) => screen.getByRole("tab", { name });
const isSelected = (name: string) => tab(name).getAttribute("aria-selected") === "true";
const prompt = () => screen.getByRole<HTMLTextAreaElement>("textbox", { name: "Ask Counsel anything" });

afterEach(() => {
  cleanup();
  vi.restoreAllMocks();
});

describe("Agents list", () => {
  test("lists recently used then all agents by name", async () => {
    const { ranAt } = await renderTab();
    expect(screen.getByRole("heading", { level: 2, name: "Agents" })).toBeTruthy();
    // Never run: no Recently used.
    expect(screen.queryByRole("list", { name: "Recently used" })).toBeNull();
    expect(rowNames("All agents")).toEqual(BY_NAME);

    ranAt("document-review", new Date(2026, 11, 4, 9, 0));
    ranAt("nda-review", new Date(2026, 11, 5, 9, 0));
    ranAt("term-sheet-conformer", new Date(2026, 11, 6, 9, 0));
    ranAt("key-terms-summary", new Date(2026, 11, 3, 9, 0));
    expect(rowNames("Recently used")).toEqual(["Term Sheet Conformer", "NDA Review", "Document Review"]);
    expect(rowNames("All agents")).toEqual(BY_NAME);
    expect(
      list("Recently used").compareDocumentPosition(list("All agents")) & Node.DOCUMENT_POSITION_FOLLOWING,
    ).toBeTruthy();

    // A row: the monogram tile (decorative), the name and the one-line description.
    const row = rows("All agents")[3]!;
    expect(within(row).getByText("NR").getAttribute("aria-hidden")).toBe("true");
    expect(within(row).getByText("Reviews an NDA against the firm's playbook")).toBeTruthy();
    expect(within(rows("All agents")[2]!).getByText("KTS")).toBeTruthy();
  });

  test("search and filters narrow the list", async () => {
    const { ranAt } = await renderTab();
    ranAt("nda-review", new Date(2026, 11, 5, 9, 0));
    expect(["All", "Starred", "Word", "Outlook"].map((name) => pressed(pill(name)))).toEqual([
      "true",
      "false",
      "false",
      "false",
    ]);

    // By name, whatever the case; the sections give way to the matches.
    fireEvent.change(search(), { target: { value: "nda" } });
    expect(rowNames("Agents")).toEqual(["NDA Review"]);
    expect(screen.queryByRole("list", { name: "Recently used" })).toBeNull();
    expect(screen.queryByRole("list", { name: "All agents" })).toBeNull();
    // By description.
    fireEvent.change(search(), { target: { value: "CLAUSE BANK" } });
    expect(rowNames("Agents")).toEqual(["Clause Benchmarking"]);
    fireEvent.change(search(), { target: { value: "" } });

    fireEvent.click(pill("Outlook"));
    expect(pressed(pill("Outlook"))).toBe("true");
    expect(pressed(pill("All"))).toBe("false");
    expect(rowNames("Agents")).toEqual(["Key Terms Summary"]);

    fireEvent.click(pill("Word"));
    expect(pressed(pill("Outlook"))).toBe("false");
    expect(rowNames("Agents")).toEqual(BY_NAME);
    fireEvent.change(search(), { target: { value: "review" } });
    expect(rowNames("Agents")).toEqual(["Document Review", "NDA Review"]);
    fireEvent.change(search(), { target: { value: "lease" } });
    expect(screen.queryByRole("list", { name: "Agents" })).toBeNull();
    expect(screen.getByText("No agents match.")).toBeTruthy();

    fireEvent.change(search(), { target: { value: "  " } });
    fireEvent.click(pill("All"));
    expect(rowNames("Recently used")).toEqual(["NDA Review"]);
    expect(rowNames("All agents")).toEqual(BY_NAME);
  });

  test("star toggles and shows in Starred", async () => {
    const { store, onOpen } = await renderTab();
    const star = screen.getByRole("button", { name: "Star NDA Review" });
    expect(pressed(star)).toBe("false");

    fireEvent.click(star);
    const unstar = screen.getByRole("button", { name: "Unstar NDA Review" });
    expect(pressed(unstar)).toBe("true");
    expect(store.getState().prefs.starred).toEqual(["nda-review"]);
    expect(onOpen).not.toHaveBeenCalled();

    fireEvent.click(pill("Starred"));
    expect(rowNames("Agents")).toEqual(["NDA Review"]);

    fireEvent.click(screen.getByRole("button", { name: "Unstar NDA Review" }));
    expect(store.getState().prefs.starred).toEqual([]);
    expect(screen.getByText("No agents match.")).toBeTruthy();
  });

  test("Run and the star are reachable by keyboard", async () => {
    const { onRun, onOpen } = await renderTab();
    act(() => search().focus());
    const stops: string[] = [];
    while (stops.length < 30 && nameOf(document.activeElement) !== "Run NDA Review") {
      pressTab();
      stops.push(nameOf(document.activeElement));
    }
    expect(stops).toEqual([
      "All",
      "Starred",
      "Word",
      "Outlook",
      ...["Clause Benchmarking", "Document Review", "Key Terms Summary"].flatMap((name) => [
        name,
        `Run ${name}`,
        `Star ${name}`,
      ]),
      "NDA Review",
      "Run NDA Review",
    ]);
    pressTab();
    expect(nameOf(document.activeElement)).toBe("Star NDA Review");

    // Enter on a button clicks it.
    fireEvent.click(screen.getByRole("button", { name: "Run NDA Review" }));
    expect(onRun).toHaveBeenCalledWith(ndaReview);
    expect(onOpen).not.toHaveBeenCalled();
    fireEvent.click(screen.getByRole("button", { name: "NDA Review" }));
    expect(onOpen).toHaveBeenCalledWith("nda-review");
  });

  test("a click anywhere else on a row opens its details", async () => {
    const { onOpen } = await renderTab();
    fireEvent.click(screen.getByText("Lists the key terms, each cited"));
    expect(onOpen).toHaveBeenCalledWith("key-terms-summary");
  });

  test("hidden Run and star take no taps; hover, focus in the row or starring shows them", async () => {
    const { store } = await renderTab();
    // jsdom applies the classes' rules (not :hover): what an un-hovered row's actions do with a tap.
    const pointerEvents = (name: string) =>
      getComputedStyle(screen.getByRole("button", { name }).closest("[data-agent-action]")!).pointerEvents;
    expect(pointerEvents("Run NDA Review")).toBe("none");
    expect(pointerEvents("Star NDA Review")).toBe("none");

    act(() => store.getState().toggleStar("nda-review"));
    expect(pointerEvents("Unstar NDA Review")).toBe("auto");
    expect(pointerEvents("Run NDA Review")).toBe("none");

    // jsdom can't match a state inside a descendant rule, so read the row's rules for its actions on hover and focus.
    const row = rows("All agents")[0]!;
    const actionRules = (state: string) =>
      Array.from(document.styleSheets)
        .flatMap((sheet) => Array.from(sheet.cssRules))
        .filter((rule) =>
          Array.from(row.classList).some((cls) => rule.cssText.startsWith(`.${cls}:${state} [data-agent-action] {`)),
        )
        .map((rule) => rule.cssText.replace(/^[^{]*\{\s*|\s*\}$/g, ""))
        .sort();
    for (const state of ["hover", "focus-within"]) {
      expect(actionRules(state)).toEqual(["opacity: 1;", "pointer-events: auto;"]);
    }
  });

  test("with no agents, it says none are available", async () => {
    await renderTab({ agents: [] });
    expect(
      screen.getByText("No agents are available. Check that the Counsel service is running."),
    ).toBeTruthy();
    expect(screen.queryByRole("searchbox")).toBeNull();
  });
});

describe("Agent details", () => {
  /** The values listed under a fact's label. */
  function fact(label: string): (string | null)[] {
    const term = screen.getByText(label, { selector: "dt" });
    const group = term.parentElement;
    if (group === null) throw new Error(`No group for ${label}`);
    return within(group)
      .getAllByRole("definition")
      .map((dd) => dd.textContent);
  }

  const usedAt = (runs: number, at: Date): AgentPrefs => ({
    starred: [],
    usage: { [keyTerms.id]: { runs, lastUsedAt: at.toISOString() } },
  });

  test("details show works in, needs, runs, last used and instructions", () => {
    const { onBack, onToggleStar, onRun, rerender } = renderDetails({
      prefs: usedAt(3, new Date(2026, 11, 5, 18, 30)),
    });
    const title = screen.getByRole("heading", { level: 2, name: "Key Terms Summary" });
    expect(document.activeElement).toBe(title);
    expect(screen.getByText("General")).toBeTruthy();
    expect(fact("Works in")).toEqual(["Word", "Outlook (reading)"]);
    expect(fact("Needs")).toEqual(["Nothing"]);
    expect(fact("Runs")).toEqual(["3 runs by you"]);
    expect(fact("Last used")).toEqual(["Yesterday"]);
    expect(
      within(screen.getByRole("list", { name: "Instructions" }))
        .getAllByRole("listitem")
        .map((li) => li.textContent),
    ).toEqual(keyTerms.instructions);

    // The description is cut past 160 characters, at a word.
    const more = screen.getByRole("button", { name: "Show more" });
    expect(more.getAttribute("aria-expanded")).toBe("false");
    const about = document.getElementById(more.getAttribute("aria-controls") ?? "");
    expect(about?.textContent).toBe(
      "Reads the open document and lists its key commercial terms (effective date, term, renewal, fees, payment, liability cap, survival and governing law), each cited…",
    );
    fireEvent.click(more);
    expect(about?.textContent).toBe(keyTerms.about);
    expect(screen.getByRole("button", { name: "Show less" }).getAttribute("aria-expanded")).toBe("true");

    fireEvent.click(screen.getByRole("button", { name: "Back to agents" }));
    expect(onBack).toHaveBeenCalled();
    fireEvent.click(screen.getByRole("button", { name: "Star Key Terms Summary" }));
    expect(onToggleStar).toHaveBeenCalledWith("key-terms-summary");
    fireEvent.click(screen.getByRole("button", { name: "Run agent" }));
    expect(onRun).toHaveBeenCalledWith(keyTerms);

    rerender({ prefs: { starred: [keyTerms.id], usage: usedAt(1, new Date(2026, 11, 6, 12, 45)).usage } });
    expect(pressed(screen.getByRole("button", { name: "Unstar Key Terms Summary" }))).toBe("true");
    expect(fact("Runs")).toEqual(["1 run by you"]);
    expect(fact("Last used")).toEqual(["2 hours ago"]);
    rerender({ prefs: usedAt(2, new Date(2026, 10, 26, 9, 0)) });
    expect(fact("Last used")).toEqual(["Last week"]);

    // Never run, needing a source, with a short description.
    rerender({ agent: conformer, prefs: { starred: [], usage: {} } });
    expect(fact("Works in")).toEqual(["Word"]);
    expect(fact("Needs")).toEqual(["A term sheet"]);
    expect(fact("Runs")).toEqual(["0 runs by you"]);
    expect(fact("Last used")).toEqual(["Never"]);
    expect(screen.getByText(conformer.about)).toBeTruthy();
    expect(screen.queryByRole("button", { name: "Show more" })).toBeNull();
  });

  test("a long description is cut at the last whole word, without trailing punctuation", () => {
    renderDetails({ agent: ndaReview });
    const more = screen.getByRole("button", { name: "Show more" });
    expect(document.getElementById(more.getAttribute("aria-controls") ?? "")?.textContent).toBe(
      "Acts as a transactional lawyer reviewing a mutual NDA, ours or the other side's. Uses the NDA playbook you attach for the firm's positions on survival…",
    );
    expect(fact("Needs")).toEqual(["An NDA playbook"]);
  });
});

describe("Run", () => {
  test("Run is disabled while a run is active", async () => {
    const { onRun } = await renderTab({ canRun: false });
    const runs = screen.getAllByRole("button", { name: /^Run / });
    expect(runs).toHaveLength(5);
    for (const run of runs) {
      expect(run.getAttribute("aria-disabled")).toBe("true");
      expect(descriptionOf(run)).toBe(BUSY);
      fireEvent.click(run);
    }
    expect(onRun).not.toHaveBeenCalled();
    cleanup();

    const { onRun: onRunAgent } = renderDetails({ agent: ndaReview, canRun: false });
    const runAgent = screen.getByRole("button", { name: "Run agent" });
    expect(runAgent.getAttribute("aria-disabled")).toBe("true");
    expect(descriptionOf(runAgent)).toBe(BUSY);
    fireEvent.click(runAgent);
    expect(onRunAgent).not.toHaveBeenCalled();
  });

  test("a Run pointed at before a run starts doesn't show the reason once it does", async () => {
    const props = {
      agents: CATALOG,
      prefs: { starred: [], usage: {} },
      onOpen: vi.fn(),
      onRun: vi.fn(),
      onToggleStar: vi.fn(),
    };
    const view = render(
      <FluentProvider theme={webLightTheme}>
        <AgentsTab {...props} canRun />
      </FluentProvider>,
    );
    const rerender = (canRun: boolean) =>
      view.rerender(
        <FluentProvider theme={webLightTheme}>
          <AgentsTab {...props} canRun={canRun} />
        </FluentProvider>,
      );
    const run = () => screen.getByRole("button", { name: "Run NDA Review" });
    // Past the tooltip's show delay.
    const wait = () => act(() => new Promise<void>((resolve) => setTimeout(resolve, 300)));

    fireEvent.pointerEnter(run());
    await wait();
    rerender(false);
    await wait();
    expect(screen.queryByRole("tooltip")).toBeNull();

    fireEvent.pointerLeave(run());
    fireEvent.pointerEnter(run());
    await wait();
    expect(screen.getByRole("tooltip").textContent).toBe(BUSY);
  });

  test("Run agent opens Threads with the chip and the starter prompt", async () => {
    await renderApp();
    await settle(() => fireEvent.click(tab("Agents")));
    await settle(() => fireEvent.click(screen.getByRole("button", { name: "NDA Review" })));
    expect(document.activeElement).toBe(screen.getByRole("heading", { level: 2, name: "NDA Review" }));

    await settle(() => fireEvent.click(screen.getByRole("button", { name: "Run agent" })));
    expect(isSelected("Threads")).toBe(true);
    expect(prompt().value).toBe("Review this NDA against the attached playbook.");
    expect(screen.getByRole("button", { name: "Remove NDA Review" })).toBeTruthy();
    expect(document.activeElement).toBe(prompt());

    // The details stay open on the Agents tab; Run on a row of the list does the same.
    await settle(() => fireEvent.click(tab("Agents")));
    await settle(() => fireEvent.click(screen.getByRole("button", { name: "Back to agents" })));
    await settle(() => fireEvent.click(screen.getByRole("button", { name: "Run Key Terms Summary" })));
    expect(isSelected("Threads")).toBe(true);
    expect(prompt().value).toBe("Summarize the key terms of this document.");
    expect(screen.getByRole("button", { name: "Remove Key Terms Summary" })).toBeTruthy();
    expect(screen.queryByRole("button", { name: "Remove NDA Review" })).toBeNull();
    expect(document.activeElement).toBe(prompt());
  });

  test("Back returns to the list as it was, with focus on the agent opened", async () => {
    await renderApp();
    await settle(() => fireEvent.click(tab("Agents")));
    fireEvent.change(search(), { target: { value: "nda" } });
    await settle(() => fireEvent.click(screen.getByText("Reviews an NDA against the firm's playbook")));
    expect(screen.getByRole("heading", { level: 2, name: "NDA Review" })).toBeTruthy();
    expect(screen.queryByRole("searchbox")).toBeNull();

    await settle(() => fireEvent.click(screen.getByRole("button", { name: "Back to agents" })));
    expect(search().value).toBe("nda");
    expect(rowNames("Agents")).toEqual(["NDA Review"]);
    expect(document.activeElement).toBe(screen.getByRole("button", { name: "NDA Review" }));
  });

  test("Back focuses the page title when the agent opened is no longer listed", async () => {
    await renderApp();
    await settle(() => fireEvent.click(tab("Agents")));
    fireEvent.click(screen.getByRole("button", { name: "Star NDA Review" }));
    fireEvent.click(pill("Starred"));
    await settle(() => fireEvent.click(screen.getByRole("button", { name: "NDA Review" })));
    // Unstarred on its page, it leaves the Starred list.
    fireEvent.click(screen.getByRole("button", { name: "Unstar NDA Review" }));

    await settle(() => fireEvent.click(screen.getByRole("button", { name: "Back to agents" })));
    expect(screen.getByText("No agents match.")).toBeTruthy();
    expect(document.activeElement).toBe(screen.getByRole("heading", { level: 2, name: "Agents" }));
  });

  test("Run starts a new thread when the current one has runs", async () => {
    const { feed } = await renderApp();
    fireEvent.change(prompt(), { target: { value: "What is the term?" } });
    await settle(() => fireEvent.keyDown(prompt(), { key: "Enter" }));

    // While the run is active, Run says why it can't.
    await settle(() => fireEvent.click(tab("Agents")));
    const run = screen.getByRole("button", { name: "Run NDA Review" });
    expect(run.getAttribute("aria-disabled")).toBe("true");
    expect(descriptionOf(run)).toBe(BUSY);
    await settle(() => fireEvent.click(run));
    expect(isSelected("Agents")).toBe(true);

    await settle(() => feed().push([1, delta("Two years.")], [2, completed]));
    expect(screen.getByRole("button", { name: "Run NDA Review" }).getAttribute("aria-disabled")).toBeNull();
    await settle(() => fireEvent.click(screen.getByRole("button", { name: "Run NDA Review" })));
    expect(isSelected("Threads")).toBe(true);
    expect(screen.queryAllByTestId("run")).toHaveLength(0);
    expect(prompt().value).toBe("Review this NDA against the attached playbook.");
    expect(screen.getByRole("button", { name: "Remove NDA Review" })).toBeTruthy();
  });
});

describe("Activity", () => {
  /** The nth made-up saved thread id. */
  const threadId = (n: number) => `00000000-0000-4000-8000-${String(n).padStart(12, "0")}`;

  /** A saved thread as the service lists it, with a completed run of each agent given, started when given. */
  function summary(id: string, title: string, runs: [AgentInfo, Date][]): ThreadSummary {
    const starts = runs.map(([, at]) => at.toISOString()).sort();
    return {
      id,
      docKey: "doc-key-1",
      title,
      createdAt: starts[0] ?? "2026-11-01T09:00:00.000Z",
      updatedAt: starts.at(-1) ?? "2026-11-01T09:00:00.000Z",
      runs: runs.map(([agent, at], index) => ({
        runId: `run-${index + 1}`,
        agentId: agent.id,
        startedAt: at.toISOString(),
        status: "completed" as const,
      })),
    };
  }

  const activity = () => screen.getByRole("tabpanel", { name: "Activity" });
  const activityRows = () =>
    within(activity())
      .getAllByRole("listitem")
      .map((row) => row.textContent);
  /** A row's first button is its title, which opens it. */
  const openButton = (title: string) => {
    const found = within(activity())
      .getAllByRole("listitem")
      .find((row) => within(row).getAllByRole("button")[0]?.textContent === title);
    const button = found === undefined ? undefined : within(found).getAllByRole("button")[0];
    if (button === undefined) throw new Error(`No thread ${title}`);
    return button;
  };

  test("Activity lists the agent's threads, newest run first", async () => {
    const { api } = fakeService(CATALOG);
    const older = Array.from({ length: 9 }, (_, index) =>
      summary(threadId(10 + index), `Older thread ${index + 1}`, [[keyTerms, new Date(2026, 10, 20 - index, 9, 0)]]),
    );
    api.listThreads.mockResolvedValue({
      threads: [
        ...older,
        // Its latest run is another agent's: it sorts by this agent's.
        summary(threadId(1), "Summarize the MSA", [
          [keyTerms, new Date(2026, 11, 5, 10, 0)],
          [documentReview, new Date(2026, 11, 6, 14, 58)],
        ]),
        summary(threadId(2), "Key Terms Summary", [
          [keyTerms, new Date(2026, 11, 4, 9, 0)],
          [keyTerms, new Date(2026, 11, 6, 13, 0)],
        ]),
        summary(threadId(3), "What is the term?", [[keyTerms, new Date(2026, 11, 6, 14, 55)]]),
      ],
    });
    renderDetails({ api });

    // Under the facts, Instructions first and shown.
    expect(screen.getAllByRole("tab")).toEqual([tab("Instructions"), tab("Activity")]);
    expect(isSelected("Instructions")).toBe(true);
    expect(
      screen.getByText("Last used", { selector: "dt" }).compareDocumentPosition(screen.getByRole("tablist")) &
        Node.DOCUMENT_POSITION_FOLLOWING,
    ).toBeTruthy();
    expect(
      within(screen.getByRole("tabpanel", { name: "Instructions" })).getByRole("list", { name: "Instructions" }),
    ).toBeTruthy();
    expect(api.listThreads).not.toHaveBeenCalled();

    fireEvent.click(tab("Activity"));
    expect(within(activity()).getByRole("progressbar", { name: "Loading activity" })).toBeTruthy();
    await settle();
    expect(api.listThreads).toHaveBeenCalledWith({ agentId: "key-terms-summary" });
    expect(screen.queryByRole("list", { name: "Instructions" })).toBeNull();
    expect(screen.queryByRole("progressbar")).toBeNull();
    // At most 10, each with when this agent last ran in it.
    const rows = activityRows();
    expect(rows.slice(0, 3)).toEqual([
      "What is the term?5 minutes ago",
      "Key Terms Summary2 hours ago",
      "Summarize the MSAYesterday",
    ]);
    expect(rows).toHaveLength(10);
    expect(rows[3]).toContain("Older thread 1");
    expect(rows[9]).toContain("Older thread 7");
    expect(screen.queryByText("Older thread 8")).toBeNull();

    // It loads again each time it is chosen.
    fireEvent.click(tab("Instructions"));
    expect(screen.getByRole("list", { name: "Instructions" })).toBeTruthy();
    await settle(() => fireEvent.click(tab("Activity")));
    expect(api.listThreads).toHaveBeenCalledTimes(2);
    expect(activityRows()).toHaveLength(10);
  });

  test("Activity says when there are no runs, and retries a failed load", async () => {
    const { api } = fakeService(CATALOG);
    let failLoad!: (error: unknown) => void;
    api.listThreads
      .mockReturnValueOnce(
        new Promise((_, reject) => {
          failLoad = reject;
        }),
      )
      .mockResolvedValueOnce({ threads: [] });
    renderDetails({ api });
    await settle(() => fireEvent.click(tab("Activity")));
    expect(screen.getByRole("progressbar", { name: "Loading activity" })).toBeTruthy();

    await settle(() => failLoad(new Error("unreachable")));
    expect(screen.queryByRole("progressbar")).toBeNull();
    expect(within(activity()).getByText("Counsel couldn't load this agent's activity.")).toBeTruthy();

    const retry = screen.getByRole("button", { name: "Retry" });
    act(() => retry.focus());
    await settle(() => fireEvent.click(retry));
    expect(api.listThreads).toHaveBeenCalledTimes(2);
    expect(api.listThreads).toHaveBeenLastCalledWith({ agentId: "key-terms-summary" });
    expect(screen.queryByText("Counsel couldn't load this agent's activity.")).toBeNull();
    // Retry goes away with the notice: focus moves on to what loaded rather than falling to the page.
    expect(document.activeElement).toBe(within(activity()).getByText("No runs yet."));
  });

  test("Activity's Retry after a load found the service gone reconnects first", async () => {
    const { api } = fakeService(CATALOG);
    api.listThreads
      .mockRejectedValueOnce(new CounselError({ kind: "network", userMessageKey: "run.failed.unavailable" }))
      .mockResolvedValueOnce({ threads: [] });
    const onReconnect = vi.fn<() => Promise<void>>(() => Promise.resolve());
    renderDetails({ api, onReconnect });
    await settle(() => fireEvent.click(tab("Activity")));
    expect(within(activity()).getByText("Counsel couldn't load this agent's activity.")).toBeTruthy();

    await settle(() => fireEvent.click(screen.getByRole("button", { name: "Retry" })));

    expect(onReconnect).toHaveBeenCalledTimes(1);
    expect(api.listThreads).toHaveBeenCalledTimes(2);
    expect(within(activity()).getByText("No runs yet.")).toBeTruthy();
  });

  test("opening a thread from Activity shows it in Threads", async () => {
    const { api } = await renderApp();
    api.listThreads.mockResolvedValue({
      threads: [summary(THREAD_ID, "Northwind MSA review", [[documentReview, new Date(2026, 11, 1, 10, 0)]])],
    });
    api.getThread.mockRejectedValueOnce(new Error("unreachable")).mockResolvedValueOnce(
      savedThread(
        [
          savedRun({
            agentId: documentReview.id,
            prompt: documentReview.starterPrompt,
            sources: [],
            answer: "The agreement has no notices clause.",
          }),
        ],
        { title: "Northwind MSA review" },
      ),
    );
    // History is open in Threads meanwhile.
    const historyButton = () => screen.getByRole("button", { name: "History" });
    await settle(() => fireEvent.click(historyButton()));
    await settle(() => fireEvent.click(tab("Agents")));
    await settle(() => fireEvent.click(screen.getByRole("button", { name: "Document Review" })));
    await settle(() => fireEvent.click(tab("Activity")));
    expect(api.listThreads).toHaveBeenLastCalledWith({ agentId: "document-review" });

    // A thread that doesn't load says so; nothing opens.
    await settle(() => fireEvent.click(openButton("Northwind MSA review")));
    expect(api.getThread).toHaveBeenCalledWith(THREAD_ID);
    expect(within(activity()).getByText("Counsel couldn't open this thread.")).toBeTruthy();
    expect(isSelected("Agents")).toBe(true);

    await settle(() => fireEvent.click(openButton("Northwind MSA review")));
    expect(api.getThread).toHaveBeenCalledTimes(2);
    expect(isSelected("Threads")).toBe(true);
    expect(screen.queryByRole("heading", { name: "History" })).toBeNull();
    expect(historyButton().getAttribute("aria-expanded")).toBe("false");
    expect(screen.getByRole("heading", { name: "Northwind MSA review" })).toBeTruthy();
    expect(screen.getByText(documentReview.starterPrompt)).toBeTruthy();
    expect(screen.getByTestId("answer").textContent).toBe("The agreement has no notices clause.");
    expect(document.activeElement).toBe(prompt());

    // The open thread's row just shows it.
    await settle(() => fireEvent.click(tab("Agents")));
    expect(within(activity()).queryByText("Counsel couldn't open this thread.")).toBeNull();
    await settle(() => fireEvent.click(openButton("Northwind MSA review")));
    expect(isSelected("Threads")).toBe(true);
    expect(api.getThread).toHaveBeenCalledTimes(2);
    expect(document.activeElement).toBe(prompt());
  });

  test("Activity loads again when Agents shows again, listing a run made meanwhile", async () => {
    const { api, feed } = await renderApp();
    const reloaded = deferred<ThreadsResponse>();
    api.listThreads.mockResolvedValueOnce({ threads: [] }).mockReturnValueOnce(reloaded.promise);
    await settle(() => fireEvent.click(tab("Agents")));
    await settle(() => fireEvent.click(screen.getByRole("button", { name: "Key Terms Summary" })));
    await settle(() => fireEvent.click(tab("Activity")));
    expect(within(activity()).getByText("No runs yet.")).toBeTruthy();

    await settle(() => fireEvent.click(screen.getByRole("button", { name: "Run agent" })));
    await settle(() => fireEvent.keyDown(prompt(), { key: "Enter" }));
    await settle(() => feed().push([1, delta("The term is two years.")], [2, completed]));
    expect(api.listThreads).toHaveBeenCalledTimes(1);

    await settle(() => fireEvent.click(tab("Agents")));
    expect(api.listThreads).toHaveBeenCalledTimes(2);
    expect(api.listThreads).toHaveBeenLastCalledWith({ agentId: "key-terms-summary" });
    // Until it lands, what was listed stays, without a spinner.
    expect(within(activity()).getByText("No runs yet.")).toBeTruthy();
    expect(within(activity()).queryByRole("progressbar")).toBeNull();

    await settle(() =>
      reloaded.resolve({ threads: [summary(THREAD_ID, "Key Terms Summary", [[keyTerms, new Date()]])] }),
    );
    expect(activityRows()).toEqual(["Key Terms SummaryNow"]);
  });

  test("while a run is active, other threads say why; the open one shows it", async () => {
    const { api, feed } = await renderApp();
    api.listThreads.mockResolvedValue({
      threads: [
        summary(THREAD_ID, "Document Review", [[documentReview, new Date(2026, 11, 6, 9, 0)]]),
        summary(threadId(1), "Earlier review", [[documentReview, new Date(2026, 11, 5, 9, 0)]]),
      ],
    });
    await settle(() => fireEvent.click(tab("Agents")));
    await settle(() => fireEvent.click(screen.getByRole("button", { name: "Run Document Review" })));
    await settle(() => fireEvent.keyDown(prompt(), { key: "Enter" }));
    // History is open in Threads meanwhile.
    await settle(() => fireEvent.click(screen.getByRole("button", { name: "History" })));
    await settle(() => fireEvent.click(tab("Agents")));
    // Run, it is under Recently used too.
    await settle(() =>
      fireEvent.click(within(list("All agents")).getByRole("button", { name: "Document Review" })),
    );
    await settle(() => fireEvent.click(tab("Activity")));

    const earlier = openButton("Earlier review");
    expect(earlier.getAttribute("aria-disabled")).toBe("true");
    expect(descriptionOf(earlier)).toBe(BUSY);
    await settle(() => fireEvent.click(earlier));
    expect(api.getThread).not.toHaveBeenCalled();
    expect(isSelected("Agents")).toBe(true);

    const current = openButton("Document Review");
    expect(current.getAttribute("aria-disabled")).toBeNull();
    await settle(() => fireEvent.click(current));
    expect(isSelected("Threads")).toBe(true);
    expect(api.getThread).not.toHaveBeenCalled();
    expect(screen.queryByRole("heading", { name: "History" })).toBeNull();
    expect(screen.getAllByTestId("run")).toHaveLength(1);
    expect(screen.getByRole("button", { name: "Stop" })).toBeTruthy();
    expect(document.activeElement).toBe(prompt());

    await settle(() => feed().push([1, delta("No issues found.")], [2, completed]));
    await settle(() => fireEvent.click(tab("Agents")));
    expect(openButton("Earlier review").getAttribute("aria-disabled")).toBeNull();
  });
});
