import { FluentProvider, webLightTheme } from "@fluentui/react-components";
import { createFakeWordDocument, northwindMsa } from "@counsel/office-gateway";
import type { LibraryDoc, LibraryDocumentType, LibrarySearchResult, Matter } from "@counsel/shared";
import { act, cleanup, fireEvent, render, screen, within } from "@testing-library/react";
import { afterEach, describe, expect, test, vi } from "vitest";
import type { ApiClient, LibrarySearchQuery } from "../src/api/apiClient";
import { App } from "../src/app/App";
import { createComposerStore, type SourceRef } from "../src/composer/composerStore";
import { LibraryTab, type LibraryTabProps } from "../src/features/library/LibraryTab";
import { deferred, fakeHost, fakeService, memoryStore, sourceOf } from "./threadHarness";

const MATTERS: Matter[] = [
  { id: "northwind", name: "Northwind · Supply MSA" },
  { id: "harbor-lane", name: "Harbor Lane · Mutual NDA" },
  { id: "contoso", name: "Contoso · Logistics services" },
];

function result(
  id: string,
  fileName: string,
  title: string,
  matter: string | undefined,
  type: LibraryDocumentType,
  date: string,
  snippet: string,
  marks: [number, number][] = [],
): LibrarySearchResult {
  const inMatter = matter === undefined ? {} : { matter };
  return { id, title, fileName, ...inMatter, type, date, snippet: { text: snippet, marks } };
}

/** The Library's fifteen documents as an empty query lists them (their real names and snippets, shortened). */
const DOCS: LibrarySearchResult[] = [
  result(
    "northwind-contoso-msa-2025",
    "Contoso MSA 2025 (signed).pdf",
    "Contoso MSA 2025 (signed)",
    "northwind",
    "precedent",
    "2025-09-15",
    "Contoso MSA 2025 (signed)\n\nMaster Supply Agreement dated September 15, 2025 between Contoso Ltd. and Fairway…",
  ),
  result(
    "northwind-pricing-email",
    "RE Fairway pricing.msg",
    "Fairway Foods pricing email",
    "northwind",
    "other",
    "2026-11-18",
    "RE: Fairway pricing\n\nFrom: Daniel Brooks, Fairway Foods LLC…",
  ),
  result(
    "northwind-msa-playbook-buy",
    "Supply MSA playbook (buy-side).docx",
    "Supply MSA playbook (buy-side)",
    "northwind",
    "playbook",
    "2026-06-01",
    "Supply MSA playbook (buy-side)\n\nFairway Foods LLC positions for master supply agreements…",
  ),
  result(
    "northwind-term-sheet-v2",
    "Term Sheet v2.pdf",
    "Term Sheet v2",
    "northwind",
    "termSheet",
    "2026-10-30",
    "Term Sheet v2\n\nMaster Supply Agreement between Northwind Traders, Inc. and Fairway Foods LLC. Proposed terms…",
  ),
  result(
    "northwind-term-sheet-v3",
    "Term Sheet v3.pdf",
    "Term Sheet v3",
    "northwind",
    "termSheet",
    "2026-11-20",
    "Term Sheet v3\n\nMaster Supply Agreement between Northwind Traders, Inc. and Fairway Foods LLC. Agreed terms…",
  ),
  result(
    "harbor-lane-call-notes",
    "Harbor Lane call notes.docx",
    "Harbor Lane intro call notes",
    "harbor-lane",
    "other",
    "2026-02-20",
    "Harbor Lane intro call notes\n\nCall on February 20, 2026 with Harbor Lane Robotics Ltd.…",
  ),
  result(
    "harbor-lane-issues-list",
    "Harbor Lane NDA issues.docx",
    "Harbor Lane NDA issues list",
    "harbor-lane",
    "other",
    "2026-03-01",
    "Harbor Lane NDA issues list\n\nHarbor Lane’s draft Mutual Non-Disclosure Agreement…",
  ),
  result(
    "harbor-lane-nda-2024",
    "Northwind Analytics NDA 2024.pdf",
    "Northwind Analytics NDA 2024 (signed)",
    "harbor-lane",
    "precedent",
    "2024-05-02",
    "Northwind Analytics NDA 2024 (signed)\n\nMutual Non-Disclosure Agreement dated May 2, 2024…",
  ),
  result(
    "contoso-renewal-email",
    "RE Contoso renewal.msg",
    "Contoso renewal email",
    "contoso",
    "other",
    "2026-10-02",
    "RE: Contoso renewal\n\nFrom: Daniel Brooks, Fairway Foods LLC…",
  ),
  result(
    "contoso-sow-3",
    "Contoso SOW 3 (signed).pdf",
    "Contoso SOW 3 (signed)",
    "contoso",
    "precedent",
    "2025-11-03",
    "Contoso SOW 3 (signed)\n\nStatement of Work No. 3 dated November 3, 2025…",
  ),
  result(
    "firm-clause-bank-2022",
    "Clause bank 2022.docx",
    "Clause bank (2022, superseded)",
    undefined,
    "clauseBank",
    "2022-03-01",
    "Clause bank (2022, superseded)\n\nSuperseded on April 1, 2026 by the 2026 clause bank.…",
  ),
  result(
    "firm-clause-bank-2026",
    "Clause bank 2026.docx",
    "Clause bank (2026)",
    undefined,
    "clauseBank",
    "2026-04-01",
    "Clause bank (2026)\n\nApproved variants of the clauses the firm negotiates most often…",
  ),
  result(
    "firm-msa-template-buy",
    "MSA template (buy-side).docx",
    "MSA template (buy-side)",
    undefined,
    "precedent",
    "2026-02-10",
    "MSA template (buy-side)\n\nThe firm’s form of master supply agreement for clients who buy products.…",
  ),
  result(
    "firm-mutual-nda-playbook",
    "Mutual NDA playbook.docx",
    "Mutual NDA playbook",
    undefined,
    "playbook",
    "2026-01-15",
    "Mutual NDA playbook\n\nThe firm’s positions for mutual NDAs…",
  ),
  result(
    "firm-msa-playbook-sell",
    "Supply MSA playbook (sell-side).docx",
    "Supply MSA playbook (sell-side)",
    undefined,
    "playbook",
    "2026-06-01",
    "Supply MSA playbook (sell-side)\n\nThe firm’s positions for master supply agreements where our client sells…",
  ),
];

const byId = (id: string): LibrarySearchResult => {
  const found = DOCS.find((doc) => doc.id === id);
  if (found === undefined) throw new Error(`No document ${id}`);
  return found;
};
const termSheetV3 = byId("northwind-term-sheet-v3");

/** What the service answers for "net" (its real ranking and snippets). */
const NET: LibrarySearchResult[] = [
  {
    ...byId("firm-msa-playbook-sell"),
    snippet: {
      text:
        "…partner.\n\nPayment\n\nOpening position: Net 30 from receipt of invoice, with interest on late payments at " +
        "one percent (1%) per month. Fallback: Net 45. Net 60 or…",
      marks: [
        [38, 41],
        [142, 145],
        [150, 153],
      ],
    },
  },
  {
    ...termSheetV3,
    snippet: {
      text:
        "…is to reflect them.\n\nPayment terms: Net 45 from receipt of invoice.\n\nLiability cap: fees paid in the " +
        "twelve (12) months preceding the claim.\n\nMonthly fee: $40,…",
      marks: [[37, 40]],
    },
  },
];

/** A fake of the service's search: an empty query lists the documents the filters allow; "net" finds NET. */
function searchFixture({ q, matter, type }: LibrarySearchQuery): Promise<{ results: LibrarySearchResult[] }> {
  const found = q === "" ? DOCS : q === "net" ? NET : [];
  return Promise.resolve({
    results: found.filter((doc) => (!matter || doc.matter === matter) && (!type || doc.type === type)),
  });
}

/** Term Sheet v3 as the service returns it for a preview, with a paragraph that looks like HTML. */
const termSheetV3Doc: LibraryDoc = {
  id: termSheetV3.id,
  title: termSheetV3.title,
  fileName: termSheetV3.fileName,
  matter: "northwind",
  type: "termSheet",
  date: "2026-11-20",
  text:
    "Term Sheet v3\n\nPayment terms: Net 45 from receipt of invoice.\n\nFees <b>exclude</b> VAT.\n\n" +
    "Initial term: three (3) years.",
};

const MAX_FULL = "You can attach up to 10 documents.";

/** Lets every pending promise chain settle, inside `act`. */
async function settle(fn: () => void = () => undefined): Promise<void> {
  await act(async () => {
    fn();
    await new Promise<void>((resolve) => setTimeout(resolve, 0));
  });
}

/** With fake timers: runs `fn`, then lets `ms` pass, settling the promises along the way. */
const advance = (ms: number, fn: () => void = () => undefined) =>
  act(async () => {
    fn();
    await vi.advanceTimersByTimeAsync(ms);
  });

/** A fake API for the Library: search answers as `searchFixture`; a preview is Term Sheet v3. */
function libraryApi() {
  return {
    searchLibrary: vi.fn<ApiClient["searchLibrary"]>(searchFixture),
    getLibraryDoc: vi.fn<ApiClient["getLibraryDoc"]>(() => Promise.resolve(termSheetV3Doc)),
  };
}

type TabInit = { matterId?: string; sources?: SourceRef[]; api?: ReturnType<typeof libraryApi> };

/** The Library tab over a fake API and a real composer store holding `sources`. */
function renderTab({ matterId, sources = [], api = libraryApi() }: TabInit = {}) {
  const composer = createComposerStore();
  for (const source of sources) composer.getState().addSource(source);
  const props: LibraryTabProps = { api, composer, matterId, matters: MATTERS };
  const view = render(
    <FluentProvider theme={webLightTheme}>
      <LibraryTab {...props} />
    </FluentProvider>,
  );
  const rerender = (next: Partial<LibraryTabProps>) =>
    view.rerender(
      <FluentProvider theme={webLightTheme}>
        <LibraryTab {...props} {...next} />
      </FluentProvider>,
    );
  /** The sources the composer holds, by file name. */
  const attached = () => composer.getState().sources.map((source) => source.fileName);
  return { api, composer, rerender, attached };
}

const search = () => screen.getByRole<HTMLInputElement>("searchbox", { name: "Search the Library" });
const results = () => within(screen.getByRole("list", { name: "Library" })).getAllByRole("listitem");
/** Each result's file name, in order: a row's first button. */
const fileNames = () => results().map((row) => within(row).getAllByRole("button")[0]?.textContent);
const row = (fileName: string) => {
  const found = results().find((li) => within(li).getAllByRole("button")[0]?.textContent === fileName);
  if (found === undefined) throw new Error(`No result ${fileName}`);
  return found;
};
const pill = (name: string) => within(screen.getByRole("group", { name: "Filters" })).getByRole("button", { name });
const addButton = (fileName: string) => screen.getByRole("button", { name: `Add ${fileName}` });
const pressed = (el: HTMLElement) => el.getAttribute("aria-pressed");
const hasIcon = (el: HTMLElement) => el.querySelector("svg") !== null;
const spinner = () => screen.queryByRole("progressbar", { name: "Searching the Library" });
/** The text of the element(s) that describe `el`. */
const descriptionOf = (el: HTMLElement) =>
  (el.getAttribute("aria-describedby") ?? "")
    .split(" ")
    .map((id) => document.getElementById(id)?.textContent ?? "")
    .join(" ")
    .trim();
/** The bolded parts of a result's snippet. */
const bolded = (fileName: string) => Array.from(row(fileName).querySelectorAll("strong")).map((el) => el.textContent);
/** The last query searched for. */
const lastQuery = (api: { searchLibrary: { mock: { lastCall?: [LibrarySearchQuery] } } }) =>
  api.searchLibrary.mock.lastCall?.[0];

afterEach(() => {
  cleanup();
  vi.useRealTimers();
  vi.restoreAllMocks();
});

describe("Library search", () => {
  test("an empty query lists every document", async () => {
    const { api } = renderTab();
    expect(screen.getByRole("heading", { level: 2, name: "Library" })).toBeTruthy();
    expect(spinner()).toBeTruthy();
    await settle();

    expect(api.searchLibrary).toHaveBeenCalledTimes(1);
    expect(api.searchLibrary).toHaveBeenCalledWith({ q: "", limit: 50 });
    expect(spinner()).toBeNull();
    expect(fileNames()).toEqual(DOCS.map((doc) => doc.fileName));
    expect(screen.getAllByRole("button", { name: /^Add / })).toHaveLength(15);

    // A result: its file name, the matter (or Firm) and type, then the snippet, with nothing bolded.
    const first = row("Contoso MSA 2025 (signed).pdf");
    expect(within(first).getByText("Northwind · Supply MSA · Precedent")).toBeTruthy();
    expect(within(first).getByText(/Master Supply Agreement dated September 15, 2025/)).toBeTruthy();
    expect(first.querySelector("strong")).toBeNull();
    expect(within(row("Term Sheet v3.pdf")).getByText("Northwind · Supply MSA · Term sheet")).toBeTruthy();
    expect(within(row("RE Contoso renewal.msg")).getByText("Contoso · Logistics services · Other")).toBeTruthy();
    expect(within(row("Clause bank 2026.docx")).getByText("Firm · Clause bank")).toBeTruthy();
    expect(within(row("Mutual NDA playbook.docx")).getByText("Firm · Playbook")).toBeTruthy();
    // The file name says what the snippet and meta are about.
    const name = within(row("Term Sheet v3.pdf")).getByRole("button", { name: "Term Sheet v3.pdf" });
    expect(descriptionOf(name)).toMatch(/^Northwind · Supply MSA · Term sheet\s+Term Sheet v3/);
  });

  test("typing searches after the debounce and bolds the matches", async () => {
    vi.useFakeTimers({ toFake: ["setTimeout", "clearTimeout"] });
    const { api } = renderTab();
    await advance(0);
    api.searchLibrary.mockClear();

    fireEvent.change(search(), { target: { value: "n" } });
    await advance(150);
    fireEvent.change(search(), { target: { value: "ne" } });
    await advance(150);
    fireEvent.change(search(), { target: { value: "net " } });
    await advance(199);
    expect(api.searchLibrary).not.toHaveBeenCalled();
    await advance(1);
    // Once, for the words as typed when typing paused.
    expect(api.searchLibrary).toHaveBeenCalledTimes(1);
    expect(api.searchLibrary).toHaveBeenCalledWith({ q: "net", limit: 50 });
    expect(fileNames()).toEqual(["Supply MSA playbook (sell-side).docx", "Term Sheet v3.pdf"]);
    expect(bolded("Term Sheet v3.pdf")).toEqual(["Net"]);
    expect(bolded("Supply MSA playbook (sell-side).docx")).toEqual(["Net", "Net", "Net"]);
    // The rest is text around them, as the service sent it.
    const snippet = row("Term Sheet v3.pdf").querySelector("strong")?.parentElement;
    expect(snippet?.textContent).toBe(NET[1]?.snippet.text);
    expect(snippet?.childNodes[0]?.nodeType).toBe(Node.TEXT_NODE);

    // Nothing matches; a space more is the same search.
    fireEvent.change(search(), { target: { value: "lease" } });
    await advance(200);
    expect(screen.getByText("No documents match.")).toBeTruthy();
    expect(screen.queryByRole("list", { name: "Library" })).toBeNull();
    fireEvent.change(search(), { target: { value: "lease " } });
    await advance(200);
    expect(api.searchLibrary).toHaveBeenCalledTimes(2);

    // A pill searches at once, with the words typed so far.
    fireEvent.change(search(), { target: { value: "net" } });
    await advance(0, () => fireEvent.click(pill("Playbooks")));
    expect(api.searchLibrary).toHaveBeenCalledTimes(3);
    expect(lastQuery(api)).toEqual({ q: "net", type: "playbook", limit: 50 });
    expect(fileNames()).toEqual(["Supply MSA playbook (sell-side).docx"]);
    await advance(200);
    expect(api.searchLibrary).toHaveBeenCalledTimes(3);

    // The service takes at most 200 characters.
    fireEvent.change(search(), { target: { value: "a".repeat(250) } });
    await advance(200);
    expect(lastQuery(api)?.q).toBe("a".repeat(200));
  });

  test("an older search's late answer or failure doesn't replace the latest", async () => {
    vi.useFakeTimers({ toFake: ["setTimeout", "clearTimeout"] });
    const { api } = renderTab();
    await advance(0);
    const older = deferred<{ results: LibrarySearchResult[] }>();
    const latest = deferred<{ results: LibrarySearchResult[] }>();
    api.searchLibrary.mockReturnValueOnce(older.promise).mockReturnValueOnce(latest.promise);

    fireEvent.change(search(), { target: { value: "term" } });
    await advance(200);
    fireEvent.change(search(), { target: { value: "net" } });
    await advance(200);
    expect(spinner()).toBeTruthy();
    await advance(0, () => latest.resolve({ results: NET }));
    expect(spinner()).toBeNull();
    await advance(0, () => older.resolve({ results: [termSheetV3] }));
    expect(fileNames()).toEqual(["Supply MSA playbook (sell-side).docx", "Term Sheet v3.pdf"]);

    const failing = deferred<{ results: LibrarySearchResult[] }>();
    api.searchLibrary.mockReturnValueOnce(failing.promise);
    fireEvent.change(search(), { target: { value: "lease" } });
    await advance(200);
    fireEvent.change(search(), { target: { value: "net" } });
    await advance(200);
    await advance(0, () => failing.reject(new Error("unavailable")));
    expect(screen.queryByText("Counsel couldn't load the Library.")).toBeNull();
    expect(fileNames()).toEqual(["Supply MSA playbook (sell-side).docx", "Term Sheet v3.pdf"]);
  });

  test("pills filter, and This matter needs a matter", async () => {
    const { api, rerender } = renderTab();
    await settle();
    const names = ["This matter", "Precedents", "Playbooks", "Clause bank"];
    expect(names.map((name) => pressed(pill(name)))).toEqual(["false", "false", "false", "false"]);

    // No matter: This matter says why it can't be chosen.
    const thisMatter = pill("This matter");
    expect(thisMatter.getAttribute("aria-disabled")).toBe("true");
    expect(descriptionOf(thisMatter)).toBe("Pick a matter first");
    await settle(() => fireEvent.click(thisMatter));
    expect(pressed(thisMatter)).toBe("false");
    expect(api.searchLibrary).toHaveBeenCalledTimes(1);

    // One pill at a time, with a check; the type goes with the search.
    await settle(() => fireEvent.click(pill("Precedents")));
    expect(pressed(pill("Precedents"))).toBe("true");
    expect(hasIcon(pill("Precedents"))).toBe(true);
    expect(hasIcon(pill("Playbooks"))).toBe(false);
    expect(lastQuery(api)).toEqual({ q: "", type: "precedent", limit: 50 });
    expect(fileNames()).toEqual([
      "Contoso MSA 2025 (signed).pdf",
      "Northwind Analytics NDA 2024.pdf",
      "Contoso SOW 3 (signed).pdf",
      "MSA template (buy-side).docx",
    ]);
    await settle(() => fireEvent.click(pill("Playbooks")));
    expect(pressed(pill("Precedents"))).toBe("false");
    expect(pressed(pill("Playbooks"))).toBe("true");
    expect(lastQuery(api)).toEqual({ q: "", type: "playbook", limit: 50 });
    // Choosing the chosen pill again clears it.
    await settle(() => fireEvent.click(pill("Playbooks")));
    expect(pressed(pill("Playbooks"))).toBe("false");
    expect(lastQuery(api)).toEqual({ q: "", limit: 50 });
    expect(fileNames()).toHaveLength(15);
    await settle(() => fireEvent.click(pill("Clause bank")));
    expect(lastQuery(api)).toEqual({ q: "", type: "clauseBank", limit: 50 });
    expect(fileNames()).toEqual(["Clause bank 2022.docx", "Clause bank 2026.docx"]);

    // With a matter, This matter searches the matter's documents.
    rerender({ matterId: "northwind" });
    await settle();
    expect(pill("This matter").getAttribute("aria-disabled")).toBeNull();
    expect(descriptionOf(pill("This matter"))).toBe("");
    await settle(() => fireEvent.click(pill("This matter")));
    expect(pressed(pill("This matter"))).toBe("true");
    expect(pressed(pill("Clause bank"))).toBe("false");
    expect(lastQuery(api)).toEqual({ q: "", matter: "northwind", limit: 50 });
    expect(fileNames()).toHaveLength(5);

    // Another matter searches again; no matter clears the pill.
    rerender({ matterId: "harbor-lane" });
    await settle();
    expect(lastQuery(api)).toEqual({ q: "", matter: "harbor-lane", limit: 50 });
    expect(fileNames()).toEqual([
      "Harbor Lane call notes.docx",
      "Harbor Lane NDA issues.docx",
      "Northwind Analytics NDA 2024.pdf",
    ]);
    rerender({ matterId: undefined });
    await settle();
    expect(pressed(pill("This matter"))).toBe("false");
    expect(pill("This matter").getAttribute("aria-disabled")).toBe("true");
    expect(lastQuery(api)).toEqual({ q: "", limit: 50 });
    expect(fileNames()).toHaveLength(15);
  });


  test("a failed search says so and Retry searches again", async () => {
    const api = libraryApi();
    api.searchLibrary.mockRejectedValueOnce(new Error("unavailable"));
    renderTab({ api });
    await settle();
    expect(screen.getByText("Counsel couldn't load the Library.")).toBeTruthy();
    expect(screen.queryByRole("list", { name: "Library" })).toBeNull();
    expect(spinner()).toBeNull();

    // Retry fails again: the notice stays, and Retry with it.
    const retry = screen.getByRole("button", { name: "Retry" });
    act(() => retry.focus());
    const again = deferred<{ results: LibrarySearchResult[] }>();
    api.searchLibrary.mockReturnValueOnce(again.promise);
    await settle(() => fireEvent.click(retry));
    expect(api.searchLibrary).toHaveBeenCalledTimes(2);
    expect(api.searchLibrary).toHaveBeenLastCalledWith({ q: "", limit: 50 });
    expect(spinner()).toBeTruthy();
    expect(retry.getAttribute("aria-disabled")).toBe("true");
    await settle(() => again.reject(new Error("unavailable")));
    expect(screen.getByText("Counsel couldn't load the Library.")).toBeTruthy();
    expect(retry.getAttribute("aria-disabled")).toBeNull();
    expect(document.activeElement).toBe(retry);

    // Then it works: the documents show, and focus moves on to the search box.
    await settle(() => fireEvent.click(retry));
    expect(api.searchLibrary).toHaveBeenCalledTimes(3);
    expect(screen.queryByText("Counsel couldn't load the Library.")).toBeNull();
    expect(fileNames()).toHaveLength(15);
    expect(document.activeElement).toBe(search());
  });
});

describe("Add", () => {
  test("Add attaches the document and Added removes it", async () => {
    const { composer, attached } = renderTab();
    await settle();
    const add = addButton("Term Sheet v3.pdf");
    expect(pressed(add)).toBe("false");
    expect(add.textContent).toBe("Add");

    fireEvent.click(add);
    expect(composer.getState().sources).toEqual([
      { id: "northwind-term-sheet-v3", title: "Term Sheet v3", fileName: "Term Sheet v3.pdf", type: "termSheet" },
    ]);
    expect(pressed(add)).toBe("true");
    expect(add.textContent).toBe("Added");
    expect(hasIcon(add)).toBe(true);
    // Add doesn't open the preview.
    expect(screen.queryByRole("button", { name: "Back to the Library" })).toBeNull();

    fireEvent.click(add);
    expect(attached()).toEqual([]);
    expect(pressed(add)).toBe("false");
    expect(add.textContent).toBe("Add");

    // A document attached elsewhere (the composer's picker) shows as added; sending empties the composer.
    act(() => void composer.getState().addSource(sourceOf(byId("firm-clause-bank-2026"))));
    expect(pressed(addButton("Clause bank 2026.docx"))).toBe("true");
    act(() => composer.getState().reset());
    expect(pressed(addButton("Clause bank 2026.docx"))).toBe("false");
  });

  test("Add is disabled with ten documents attached", async () => {
    const { attached } = renderTab({ sources: DOCS.slice(0, 10).map(sourceOf) });
    await settle();
    const add = addButton("Clause bank 2026.docx");
    expect(add.getAttribute("aria-disabled")).toBe("true");
    expect(descriptionOf(add)).toBe(MAX_FULL);
    fireEvent.click(add);
    expect(attached()).toHaveLength(10);
    expect(attached()).not.toContain("Clause bank 2026.docx");

    // An attached document can still be removed, which makes room.
    const added = addButton("Term Sheet v3.pdf");
    expect(pressed(added)).toBe("true");
    expect(added.getAttribute("aria-disabled")).toBeNull();
    fireEvent.click(added);
    expect(attached()).toHaveLength(9);
    expect(add.getAttribute("aria-disabled")).toBeNull();
    expect(descriptionOf(add)).toBe("");
    fireEvent.click(add);
    expect(attached()).toContain("Clause bank 2026.docx");
  });
});

describe("Preview", () => {
  test("the preview shows the text as paragraphs and can add", async () => {
    const api = libraryApi();
    const doc = deferred<LibraryDoc>();
    api.getLibraryDoc.mockReturnValueOnce(doc.promise);
    const { attached } = renderTab({ api });
    await settle();

    // A click on the result, not on Add, opens it.
    await settle(() => fireEvent.click(within(row("Term Sheet v3.pdf")).getByText(/Agreed terms/)));
    expect(api.getLibraryDoc).toHaveBeenCalledWith("northwind-term-sheet-v3");
    const title = screen.getByRole("heading", { level: 2, name: "Term Sheet v3" });
    expect(document.activeElement).toBe(title);
    expect(screen.queryByRole("searchbox")).toBeNull();
    expect(screen.getByText("Term Sheet v3.pdf · Northwind · Supply MSA · Term sheet · Nov 20, 2026")).toBeTruthy();
    expect(screen.getByRole("progressbar", { name: "Opening the document" })).toBeTruthy();

    await settle(() => doc.resolve(termSheetV3Doc));
    expect(screen.queryByRole("progressbar")).toBeNull();
    const page = screen.getByRole("region", { name: "Term Sheet v3" });
    const text = within(page).getByText("Term Sheet v3", { selector: "p" }).parentElement;
    const paragraphs = Array.from(text?.children ?? []).map((p) => `${p.tagName} ${p.textContent}`);
    expect(paragraphs).toEqual([
      "P Term Sheet v3",
      "P Payment terms: Net 45 from receipt of invoice.",
      "P Fees <b>exclude</b> VAT.",
      "P Initial term: three (3) years.",
    ]);
    // Text, never markup.
    expect(page.querySelector("b")).toBeNull();

    const add = within(page).getByRole("button", { name: "Add Term Sheet v3.pdf" });
    fireEvent.click(add);
    expect(attached()).toEqual(["Term Sheet v3.pdf"]);
    expect(pressed(add)).toBe("true");
    expect(add.textContent).toBe("Added");

    // Back: the list as it was, with focus on the document opened.
    await settle(() => fireEvent.click(screen.getByRole("button", { name: "Back to the Library" })));
    expect(screen.queryByRole("region", { name: "Term Sheet v3" })).toBeNull();
    expect(fileNames()).toHaveLength(15);
    expect(pressed(addButton("Term Sheet v3.pdf"))).toBe("true");
    expect(document.activeElement).toBe(
      within(row("Term Sheet v3.pdf")).getByRole("button", { name: "Term Sheet v3.pdf" }),
    );
  });

  test("a preview that can't load says so, and Retry loads it", async () => {
    const api = libraryApi();
    api.getLibraryDoc.mockRejectedValueOnce(new Error("unavailable"));
    renderTab({ api });
    await settle();
    await settle(() =>
      fireEvent.click(within(row("Term Sheet v3.pdf")).getByRole("button", { name: "Term Sheet v3.pdf" })),
    );
    expect(screen.getByText("Counsel couldn't open this document.")).toBeTruthy();
    // What the result already says still shows, and can be added.
    expect(screen.getByRole("heading", { level: 2, name: "Term Sheet v3" })).toBeTruthy();
    expect(screen.getByRole("button", { name: "Add Term Sheet v3.pdf" })).toBeTruthy();

    await settle(() => fireEvent.click(screen.getByRole("button", { name: "Retry" })));
    expect(api.getLibraryDoc).toHaveBeenCalledTimes(2);
    expect(screen.queryByText("Counsel couldn't open this document.")).toBeNull();
    expect(screen.getByText("Payment terms: Net 45 from receipt of invoice.")).toBeTruthy();
  });

  test("Back focuses the Library title when the document opened is no longer listed", async () => {
    const { rerender } = renderTab({ matterId: "northwind" });
    await settle();
    await settle(() => fireEvent.click(pill("This matter")));
    await settle(() =>
      fireEvent.click(within(row("Term Sheet v3.pdf")).getByRole("button", { name: "Term Sheet v3.pdf" })),
    );
    // Another matter: the list behind the preview searches again.
    rerender({ matterId: "harbor-lane" });
    await settle();

    await settle(() => fireEvent.click(screen.getByRole("button", { name: "Back to the Library" })));
    expect(fileNames()).not.toContain("Term Sheet v3.pdf");
    expect(document.activeElement).toBe(screen.getByRole("heading", { level: 2, name: "Library" }));
  });
});

describe("in the pane", () => {
  const tab = (name: string) => screen.getByRole("tab", { name });

  test("the query and preview survive a tab switch", async () => {
    vi.useFakeTimers({ toFake: ["setTimeout", "clearTimeout"] });
    const { api } = fakeService();
    api.getMatters.mockResolvedValue({ matters: MATTERS });
    api.searchLibrary.mockImplementation(searchFixture);
    api.getLibraryDoc.mockResolvedValue(termSheetV3Doc);
    render(
      <FluentProvider theme={webLightTheme}>
        <App host={fakeHost(createFakeWordDocument(northwindMsa))} api={api} storage={memoryStore()} />
      </FluentProvider>,
    );
    await advance(0);

    await advance(0, () => fireEvent.click(tab("Library")));
    fireEvent.change(search(), { target: { value: "net" } });
    await advance(200);
    await advance(0, () => fireEvent.click(pill("Playbooks")));
    expect(fileNames()).toEqual(["Supply MSA playbook (sell-side).docx"]);

    // The query and the pill.
    await advance(0, () => fireEvent.click(tab("Agents")));
    await advance(0, () => fireEvent.click(tab("Library")));
    expect(search().value).toBe("net");
    expect(pressed(pill("Playbooks"))).toBe("true");
    expect(fileNames()).toEqual(["Supply MSA playbook (sell-side).docx"]);

    // The preview, and what was added from it.
    await advance(0, () => fireEvent.click(pill("Playbooks")));
    expect(fileNames()).toEqual(["Supply MSA playbook (sell-side).docx", "Term Sheet v3.pdf"]);
    await advance(0, () =>
      fireEvent.click(within(row("Term Sheet v3.pdf")).getByRole("button", { name: "Term Sheet v3.pdf" })),
    );
    fireEvent.click(screen.getByRole("button", { name: "Add Term Sheet v3.pdf" }));

    // Threads has the document in the composer.
    await advance(0, () => fireEvent.click(tab("Threads")));
    expect(screen.getByRole("button", { name: "Remove Term Sheet v3.pdf" })).toBeTruthy();
    await advance(0, () => fireEvent.click(tab("Library")));
    expect(screen.getByRole("heading", { level: 2, name: "Term Sheet v3" })).toBeTruthy();
    expect(screen.getByText("Payment terms: Net 45 from receipt of invoice.")).toBeTruthy();
    expect(api.getLibraryDoc).toHaveBeenCalledTimes(1);

    await advance(0, () => fireEvent.click(screen.getByRole("button", { name: "Back to the Library" })));
    expect(search().value).toBe("net");
    expect(fileNames()).toEqual(["Supply MSA playbook (sell-side).docx", "Term Sheet v3.pdf"]);
    expect(pressed(addButton("Term Sheet v3.pdf"))).toBe("true");
  });
});
