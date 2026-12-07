import { expect, type JSHandle, type Page } from "@playwright/test";

/** The e2e view of the fake document the pane exposes in fake mode. */
export type CounselFake = {
  captureSnapshot(): Promise<{ paragraphs: { pid: string; text: string }[] }>;
  paragraphText(pid: string): string;
  trackedChanges(pid: string): { type: "Added" | "Deleted"; text: string }[];
  comments(pid: string): { id: string; text: string; replies?: string[] }[];
  replaceText(pid: string, text: string): void;
  /** Gives every paragraph a new id (`${pid}~r<n>`), as reopening the document does. */
  renumber(): void;
  readonly lastSelected: { pid: string; quote: string | null } | null;
};
type FakeWindow = Window & { __counselFake?: CounselFake };

/**
 * Opens the pane on the fake Word host: the Northwind MSA, or the Mutual NDA with `"nda"`. The tab keeps the fake
 * document it saved, so a reload reopens it; `fresh` opens the sample as it ships instead.
 */
export async function openPane(page: Page, doc?: "nda", options: { fresh?: boolean } = {}): Promise<void> {
  const params = new URLSearchParams({ fake: "1" });
  if (doc !== undefined) params.set("doc", doc);
  if (options.fresh === true) params.set("fresh", "1");
  await page.goto(`/word.html?${params.toString()}`);
}

/** Runs `fn` in the page on `window.__counselFake`; `text` carries a value from the test, as closures can't. */
export async function fake<R>(page: Page, fn: (f: CounselFake, text: string) => R, text = ""): Promise<R> {
  const handle = (await page.waitForFunction(() => (window as FakeWindow).__counselFake)) as JSHandle<CounselFake>;
  try {
    return await handle.evaluate(fn, text);
  } finally {
    await handle.dispose();
  }
}

/** Every paragraph's text, and how many tracked changes and comments the document holds. */
export function documentState(page: Page) {
  return fake(page, async (f) => {
    const { paragraphs } = await f.captureSnapshot();
    return {
      texts: paragraphs.map((p) => [p.pid, p.text]),
      trackedChanges: paragraphs.reduce((n, p) => n + f.trackedChanges(p.pid).length, 0),
      comments: paragraphs.reduce((n, p) => n + f.comments(p.pid).length, 0),
    };
  });
}

/** The suggestion whose row reads `title`. */
export function row(page: Page, title: string) {
  return page.getByTestId("suggestion").filter({ hasText: title });
}

export function promptBox(page: Page) {
  return page.getByRole("textbox", { name: "Ask Counsel anything" });
}

/** Shows one of the pane's tabs: "Threads", "Agents" or "Library". */
export async function openTab(page: Page, name: "Threads" | "Agents" | "Library"): Promise<void> {
  const tab = page.getByRole("tab", { name });
  await tab.click();
  await expect(tab).toHaveAttribute("aria-selected", "true");
}

/**
 * Types "@" and `filter` in an empty composer and picks the option named exactly `name` from the picker: an agent
 * (whose starter prompt then fills the composer) or a document.
 */
export async function pickFromComposer(page: Page, filter: string, name: string): Promise<void> {
  const box = promptBox(page);
  // Read-only until the agent list loads.
  await expect(box).toBeEditable();
  await box.fill(`@${filter}`);
  const picker = page.getByRole("listbox", { name: "Agents and documents" });
  await picker.getByRole("option", { name, exact: true }).click();
  await expect(picker).toBeHidden();
}

/** Searches the Library tab for `query` and adds the result `fileName` to the composer. */
export async function addFromLibrary(page: Page, query: string, fileName: string): Promise<void> {
  await openTab(page, "Library");
  await page.getByRole("searchbox", { name: "Search the Library" }).fill(query);
  const add = page.getByRole("button", { name: `Add ${fileName}` });
  await add.click();
  await expect(add).toHaveAttribute("aria-pressed", "true");
  await expect(add).toHaveText("Added");
}
