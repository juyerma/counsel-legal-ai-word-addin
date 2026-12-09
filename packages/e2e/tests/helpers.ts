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
  /** The document's settings, where the pane keeps its document key. */
  readonly settings: { get(key: string): string | undefined };
};
type FakeWindow = Window & { __counselFake?: CounselFake };

/** A status a saved thread holds for a suggestion, as `@counsel/shared`'s `SavedSuggestionStatus`. */
export type SavedSuggestionStatus =
  | "pending"
  | "applied"
  | "discarded"
  | "conflict"
  | "failed"
  | "blocked"
  | "rejected";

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

/** Picks `agent` from the composer's @ picker (filtered by `filter`) and sends its starter prompt. */
export async function runAgent(page: Page, filter: string, agent: string): Promise<void> {
  await pickFromComposer(page, filter, agent);
  await expect(page.getByRole("button", { name: `Remove ${agent}` })).toBeVisible();
  await promptBox(page).press("Enter");
}

/**
 * Picks the Term Sheet Conformer from the @ menu, sends its starter prompt, answers which term sheet to use with
 * Term Sheet v3 and waits for its 3 suggestions.
 */
export async function conform(page: Page): Promise<void> {
  const box = promptBox(page);
  // Read-only until the agent list loads.
  await expect(box).toBeEditable();
  // "@term" would also match Key Terms Summary, which the menu lists first.
  await box.fill("@conform");
  await expect(page.getByRole("listbox", { name: "Agents" })).toBeVisible();
  await box.press("Enter");
  await expect(box).toHaveValue("Conform this document to the attached term sheet.");
  await box.press("Enter");
  await page.getByRole("option", { name: "Term Sheet v3" }).click();
  await expect(page.getByTestId("suggestion")).toHaveCount(3);
}

/** Selects Reject this run and confirms it. */
export async function rejectThisRun(page: Page): Promise<void> {
  const reject = page.getByRole("button", { name: "Reject this run" });
  // Disabled while nothing it can reject was applied.
  await expect(reject).toBeEnabled();
  await reject.click();
  const dialog = page.getByRole("dialog");
  await expect(dialog).toBeVisible();
  const confirm = dialog.getByRole("button", { name: "Reject", exact: true });
  await expect(confirm).toBeEnabled();
  await confirm.click();
}

/** Requests to the service, through the pane's server, with the dev token the pane uses. */
async function serviceApi(page: Page) {
  const config = await page.request.get("/config.json");
  const { apiBase, devToken } = (await config.json()) as { apiBase: string; devToken: string };
  const headers = { authorization: `Bearer ${devToken}` };
  return {
    get: (path: string) => page.request.get(`${apiBase}${path}`, { headers }),
    delete: (path: string) => page.request.delete(`${apiBase}${path}`, { headers }),
  };
}

/** A state of the service's GitHub sign-in, as `@counsel/shared`'s `GitHubAuthStatus` has it. */
export type GitHubSignInState = "signed_out" | "pending" | "signed_in" | "env";

/** Where the service's GitHub sign-in stands. */
export async function gitHubSignInState(page: Page): Promise<GitHubSignInState> {
  const response = await (await serviceApi(page)).get("/auth/github");
  expect(response.ok()).toBe(true);
  return ((await response.json()) as { state: GitHubSignInState }).state;
}

/**
 * Signs the service out of GitHub, stopping any sign-in under way. The sign-in is the whole service's, which every
 * test shares: a test that signs in signs out when it ends, passed or not.
 */
export async function signOutOfGitHub(page: Page): Promise<void> {
  const response = await (await serviceApi(page)).delete("/auth/github");
  expect(response.ok()).toBe(true);
  expect(((await response.json()) as { state: GitHubSignInState }).state).toBe("signed_out");
}

/** Opens Settings from the pane's header, and returns it. */
export async function openSettings(page: Page) {
  await page.getByRole("button", { name: "Settings", exact: true }).click();
  const settings = page.getByRole("region", { name: "Settings", exact: true });
  await expect(settings).toBeVisible();
  return settings;
}

/** Chooses the runner named `name` in Settings, which must show. */
export async function chooseRunner(page: Page, name: "Mock (no AI, scripted)" | "GitHub Copilot"): Promise<void> {
  const radio = page.getByRole("radio", { name, exact: true });
  await radio.check();
  await expect(radio).toBeChecked();
}

/** History, while it shows. */
function historyPanel(page: Page) {
  return page.getByRole("region", { name: "History", exact: true });
}

/** Opens History from the pane's header and waits for its threads to load. */
export async function openHistory(page: Page): Promise<void> {
  await page.getByRole("button", { name: "History", exact: true }).click();
  const history = historyPanel(page);
  await expect(history).toBeVisible();
  await expect(history.getByText("Loading threads")).toBeHidden();
  await expect(history.getByText("Counsel couldn't load your threads.")).toBeHidden();
}

/** Opens the thread titled `title` from History's "This document", and waits for Threads to show it. */
export async function openThreadFromHistory(page: Page, title: string): Promise<void> {
  await page.getByRole("list", { name: "This document" }).getByRole("button", { name: title, exact: true }).click();
  await expect(historyPanel(page)).toBeHidden();
  await expect(page.getByRole("heading", { name: title, level: 2 })).toBeVisible();
}

type SavedThread = { id: string; runs: { suggestions: { status: SavedSuggestionStatus }[] }[] };

/**
 * Waits until the service holds `expected` as the statuses of the suggestions (every run's, in order) of this
 * document's one thread titled `threadTitle`, and returns the thread's id. The pane saves each status after the fact,
 * so a reload must wait for them first.
 */
export async function waitForSaved(
  page: Page,
  threadTitle: string,
  expected: SavedSuggestionStatus[],
): Promise<string> {
  const docKey = await fake(page, (f) => f.settings.get("counsel.docKey"));
  if (docKey === undefined) throw new Error("The document has no key: nothing has run on it.");
  const { get } = await serviceApi(page);
  let id: string | undefined;
  await expect
    .poll(
      async () => {
        const listed = await get(`/threads?docKey=${encodeURIComponent(docKey)}`);
        if (!listed.ok()) return `GET /threads answered ${listed.status()}`;
        const { threads } = (await listed.json()) as { threads: { id: string; title: string }[] };
        const titled = threads.filter((thread) => thread.title === threadTitle);
        const [only] = titled;
        if (only === undefined || titled.length > 1) return `${titled.length} threads titled ${threadTitle}`;
        const saved = await get(`/threads/${only.id}`);
        if (!saved.ok()) return `GET /threads/:id answered ${saved.status()}`;
        const thread = (await saved.json()) as SavedThread;
        id = thread.id;
        return thread.runs.flatMap((run) => run.suggestions.map((item) => item.status));
      },
      { message: `the saved statuses of "${threadTitle}"` },
    )
    .toEqual(expected);
  if (id === undefined) throw new Error(`No saved thread titled ${threadTitle}`);
  return id;
}
