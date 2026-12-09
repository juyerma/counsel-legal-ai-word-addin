import {
  createFakeWordDocument,
  createMemoryDocumentSettings,
  northwindMsa,
  WriteQueue,
  type Capabilities,
  type FakeWordDocument,
} from "@counsel/office-gateway";
import {
  compileQuotedEdit,
  Suggestion,
  Thread,
  type AgentInfo,
  type LibraryDocSummary,
  type LibrarySearchResult,
  type QuestionEvent,
  type QuestionOption,
  type RunEvent,
  type ThreadRunRecord,
} from "@counsel/shared";
import { vi } from "vitest";
import type { ApiClient, StreamedEvent } from "../src/api/apiClient";
import type { HostContext } from "../src/boot/boot";
import type { SourceRef } from "../src/composer/composerStore";
import type { KeyValueStore } from "../src/platform/storage";
import type { RunnerSettings } from "../src/settings/settingsStore";
import { createThreadStore } from "../src/thread/threadStore";

export const caps: Capabilities = {
  host: "word",
  platform: "Mac",
  build: "16.90",
  minimumMet: true,
  word: { getTextOptions: true, highlight: true, annotations: true, positions: false },
};

export const completed: RunEvent = {
  type: "run.completed",
  stats: { toolCalls: 0, citations: 0, edits: 0, findings: 0 },
};
export const cancelled: RunEvent = { type: "run.cancelled" };
export const delta = (text: string): RunEvent => ({ type: "answer.delta", text });
export const citation = (citationId: string, pid: string, quote: string): RunEvent => ({
  type: "citation",
  citationId,
  pid,
  quote,
});
export const suggestionEvent = (suggestion: Suggestion): RunEvent => ({ type: "suggestion", suggestion });

export const termSheetOptions: QuestionOption[] = [
  { id: "v3", label: "Term Sheet v3" },
  { id: "v2", label: "Term Sheet v2" },
];

/** A clarifying question; by default the only one asked: which term sheet to use, without free text. */
export const questionEvent = (
  questionId: string,
  init: Partial<Omit<QuestionEvent, "type" | "questionId">> = {},
): RunEvent => ({
  type: "question",
  questionId,
  index: 1,
  total: 1,
  prompt: "Which term sheet should I use?",
  options: termSheetOptions,
  allowFreeText: false,
  ...init,
});

/** The step a run shows while it waits for the answers to `n` questions (as the service emits it). */
export const askingStep = (n: number, status: "started" | "done" = "started"): RunEvent => ({
  type: "agent.step",
  stepId: "ask-1",
  kind: "thinking",
  label: n === 1 ? "Asking 1 clarifying question" : `Asking ${n} clarifying questions`,
  status,
});

/** Lets every pending promise chain run. */
export const settle = () => new Promise<void>((resolve) => setTimeout(resolve, 0));

export function deferred<T = void>() {
  let resolve!: (value: T) => void;
  let reject!: (error: unknown) => void;
  const promise = new Promise<T>((res, rej) => {
    resolve = res;
    reject = rej;
  });
  return { promise, resolve, reject };
}

/** A run's event stream that the test feeds. Like the real client, it throws the abort reason once aborted. */
export function createFeed() {
  const queue: StreamedEvent[] = [];
  let failure: Error | undefined;
  let ended = false;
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
    fail(error: Error) {
      failure = error;
      notify();
    },
    end() {
      ended = true;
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
          if (failure !== undefined) throw failure;
          if (ended) return;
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

/** Collects `raf` callbacks; `runFrame` plays them like the browser's next frame. */
export function manualFrames() {
  let pending: (() => void)[] = [];
  return {
    raf: (cb: () => void) => pending.push(cb),
    get pending() {
      return pending.length;
    },
    runFrame() {
      const callbacks = pending;
      pending = [];
      for (const cb of callbacks) cb();
    },
  };
}

export const conformer: AgentInfo = {
  id: "term-sheet-conformer",
  name: "Term Sheet Conformer",
  category: "Transactional",
  description: "Conforms a draft to the agreed terms",
  about: "Conforms the open draft to the term sheet.",
  hosts: ["word"],
  produces: ["suggestions", "answer"],
  needs: [{ kind: "source", label: "A term sheet", required: true }],
  starterPrompt: "Conform this document to the attached term sheet.",
  instructions: [],
};

/** A Library document as the service lists it, with an empty snippet. */
const libraryDoc = (doc: LibraryDocSummary): LibrarySearchResult => ({ ...doc, snippet: { text: "", marks: [] } });

export const termSheetV3 = libraryDoc({
  id: "northwind-term-sheet-v3",
  title: "Term Sheet v3",
  fileName: "Term Sheet v3.pdf",
  matter: "northwind",
  type: "termSheet",
  date: "2026-11-20",
});
export const termSheetV2 = libraryDoc({
  id: "northwind-term-sheet-v2",
  title: "Term Sheet v2",
  fileName: "Term Sheet v2.pdf",
  matter: "northwind",
  type: "termSheet",
  date: "2026-10-30",
});

/**
 * Eight of the Library's documents (their real ids, names and dates), listed as the service lists them: by matter
 * (Northwind, Harbor Lane, then the firm's), then by title.
 */
export const libraryDocs: LibrarySearchResult[] = [
  libraryDoc({
    id: "northwind-pricing-email",
    title: "Fairway Foods pricing email",
    fileName: "RE Fairway pricing.msg",
    matter: "northwind",
    type: "other",
    date: "2026-11-18",
  }),
  libraryDoc({
    id: "northwind-msa-playbook-buy",
    title: "Supply MSA playbook (buy-side)",
    fileName: "Supply MSA playbook (buy-side).docx",
    matter: "northwind",
    type: "playbook",
    date: "2026-06-01",
  }),
  termSheetV2,
  termSheetV3,
  libraryDoc({
    id: "harbor-lane-call-notes",
    title: "Harbor Lane intro call notes",
    fileName: "Harbor Lane call notes.docx",
    matter: "harbor-lane",
    type: "other",
    date: "2026-02-20",
  }),
  libraryDoc({
    id: "harbor-lane-nda-2024",
    title: "Northwind Analytics NDA 2024 (signed)",
    fileName: "Northwind Analytics NDA 2024.pdf",
    matter: "harbor-lane",
    type: "precedent",
    date: "2024-05-02",
  }),
  libraryDoc({
    id: "firm-clause-bank-2026",
    title: "Clause bank (2026)",
    fileName: "Clause bank 2026.docx",
    type: "clauseBank",
    date: "2026-04-01",
  }),
  libraryDoc({
    id: "firm-mutual-nda-playbook",
    title: "Mutual NDA playbook",
    fileName: "Mutual NDA playbook.docx",
    type: "playbook",
    date: "2026-01-15",
  }),
];

/** The source chip a Library document becomes. */
export const sourceOf = ({ id, title, fileName, type }: LibrarySearchResult): SourceRef => ({
  id,
  title,
  fileName,
  type,
});

/** The pid's place in the Northwind MSA. */
export function ordinalOf(pid: string): number {
  const ordinal = northwindMsa.paragraphs.findIndex((p) => p.pid === pid);
  if (ordinal === -1) throw new Error(`No Northwind paragraph ${pid}`);
  return ordinal;
}

function northwindText(pid: string): string {
  return northwindMsa.paragraphs[ordinalOf(pid)]?.text ?? "";
}

type SuggestionInit = { id: string; pid: string; title: string; rationale?: string };

/** An edit replacing `find` with `replace` in a Northwind paragraph, as the agent would compile it. */
export function editSuggestion(init: SuggestionInit & { find: string; replace: string }): Suggestion {
  const baseText = northwindText(init.pid);
  const compiled = compileQuotedEdit(baseText, { find: init.find, replace: init.replace });
  if (!compiled.ok) throw new Error(`Can't compile ${init.id}: ${compiled.reason}`);
  return {
    id: init.id,
    runId: "run-1",
    kind: "edit",
    title: init.title,
    ...(init.rationale === undefined ? {} : { rationale: init.rationale }),
    risk: "low",
    riskTags: [],
    pid: init.pid,
    ordinal: ordinalOf(init.pid),
    quote: init.find,
    baseText,
    ops: compiled.ops,
  };
}

export function flagSuggestion(init: SuggestionInit & { quote: string }): Suggestion {
  return {
    id: init.id,
    runId: "run-1",
    kind: "flag",
    title: init.title,
    ...(init.rationale === undefined ? {} : { rationale: init.rationale }),
    risk: "medium",
    riskTags: [],
    pid: init.pid,
    ordinal: ordinalOf(init.pid),
    quote: init.quote,
    baseText: northwindText(init.pid),
    ops: [],
  };
}

/** A paragraph's first words, at most 120 characters, as the agent quotes a paragraph suggestion's target. */
function excerptOf(text: string): string {
  if (text.length <= 120) return text;
  const cut = text.lastIndexOf(" ", 120);
  return text.slice(0, cut > 0 ? cut : 120);
}

/** A new paragraph reading `text` after (or `before`) a Northwind paragraph, quoting the anchor's first words. */
export function insertSuggestion(
  init: SuggestionInit & { text: string; position?: "before" | "after"; quote?: string },
): Suggestion {
  const baseText = northwindText(init.pid);
  return Suggestion.parse({
    id: init.id,
    runId: "run-1",
    kind: "insertParagraph",
    title: init.title,
    ...(init.rationale === undefined ? {} : { rationale: init.rationale }),
    risk: "low",
    riskTags: [],
    pid: init.pid,
    ordinal: ordinalOf(init.pid),
    quote: init.quote ?? excerptOf(baseText),
    baseText,
    ops: [],
    paragraph: { position: init.position ?? "after", text: init.text },
  });
}

/** Deleting a Northwind paragraph, quoting its first words. */
export function deleteSuggestion(init: SuggestionInit & { quote?: string }): Suggestion {
  const baseText = northwindText(init.pid);
  return Suggestion.parse({
    id: init.id,
    runId: "run-1",
    kind: "deleteParagraph",
    title: init.title,
    ...(init.rationale === undefined ? {} : { rationale: init.rationale }),
    risk: "high",
    riskTags: ["deletion"],
    pid: init.pid,
    ordinal: ordinalOf(init.pid),
    quote: init.quote ?? excerptOf(baseText),
    baseText,
    ops: [],
  });
}

/** The Term Sheet Conformer's three suggestions on the Northwind MSA, in document order. */
export const paymentSuggestion = editSuggestion({
  id: "r-s1",
  pid: "nw-payment",
  title: "Payment terms to Net 45",
  rationale: "Term Sheet v3 sets payment at Net 45.",
  find: "thirty (30)",
  replace: "forty-five (45)",
});
export const renewalFlag = flagSuggestion({
  id: "r-s2",
  pid: "nw-renewal",
  title: "Renewal isn't in the term sheet",
  rationale: "Term Sheet v3 doesn't address renewal.",
  quote: "renews automatically for successive one-year periods",
});
export const liabilitySuggestion = editSuggestion({
  id: "r-s3",
  pid: "nw-liability",
  title: "Cap liability at 12 months' fees",
  rationale: "Term Sheet v3 caps liability at twelve months' fees.",
  find: "six (6)",
  replace: "twelve (12)",
});

/** A notices clause after the entire-agreement clause (10.2) of the Northwind MSA. */
export const noticesInsert = insertSuggestion({
  id: "p-s1",
  pid: "nw-30",
  title: "Add a notices clause",
  rationale: "Section 10 has no notices clause, which a supply agreement usually has.",
  text:
    "Notices under this Agreement must be in writing and are effective when delivered to the address a Party " +
    "designates for notices.",
  quote: "This Agreement is the Parties’ entire agreement",
});

/** Deleting the late payment interest clause (5.3) of the Northwind MSA. */
export const lateInterestDelete = deleteSuggestion({
  id: "p-s2",
  pid: "nw-18",
  title: "Remove late payment interest",
  rationale: "The clause bank has no late payment interest on the customer side.",
});

/** The saved thread every run of `fakeService` joins. */
export const THREAD_ID = "0b7f3b9e-5c1d-4f7a-9e2b-6a4c8d1e2f30";

/** A run of the conformer on the Northwind MSA as the service saves it: completed, with its term sheet and no more. */
export function savedRun(init: Partial<ThreadRunRecord> = {}): ThreadRunRecord {
  return {
    runId: "run-1",
    startedAt: "2026-12-01T10:00:00.000Z",
    prompt: conformer.starterPrompt,
    agentId: conformer.id,
    sources: [sourceOf(termSheetV3)],
    status: "completed",
    steps: [],
    answer: "",
    citations: [],
    questions: [],
    suggestions: [],
    ...init,
  };
}

/** A saved thread with `runs`, as the service sends it: JSON, parsed with the contract. */
export function savedThread(runs: ThreadRunRecord[], init: Partial<Thread> = {}): Thread {
  const thread: Thread = {
    id: THREAD_ID,
    docKey: "doc-key-1",
    title: "Term Sheet Conformer",
    createdAt: "2026-12-01T10:00:00.000Z",
    updatedAt: "2026-12-01T10:05:00.000Z",
    runs,
    ...init,
  };
  return Thread.parse(JSON.parse(JSON.stringify(thread)));
}

/**
 * A fake API whose runs the test feeds (`feed(runId)`); the nth run created is `run-n`, in the saved thread
 * `THREAD_ID`. It lists `agents` (the conformer by default), the mock and a signed-in Copilot with one model, and no
 * matters, Library documents or saved threads; it accepts every suggestion status. Its GitHub sign-in is signed in,
 * and signing out or cancelling leaves it signed out.
 */
export function fakeService(agents: AgentInfo[] = [conformer]) {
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
    createRun: vi.fn<ApiClient["createRun"]>(() => Promise.resolve({ runId: `run-${++runs}`, threadId: THREAD_ID })),
    streamEvents: vi.fn<ApiClient["streamEvents"]>((runId, { signal }) => feed(runId).iterate(signal)),
    cancelRun: vi.fn<ApiClient["cancelRun"]>(() => Promise.resolve()),
    answerQuestion: vi.fn<ApiClient["answerQuestion"]>(() => Promise.resolve()),
    getProviders: vi.fn<ApiClient["getProviders"]>(() =>
      Promise.resolve({
        default: "mock",
        providers: [
          { id: "mock", available: true, models: [] },
          { id: "copilot", available: true, models: [{ id: "gpt-5", name: "GPT-5" }] },
        ],
      }),
    ),
    getAgents: vi.fn<ApiClient["getAgents"]>(() => Promise.resolve({ agents })),
    getMatters: vi.fn<ApiClient["getMatters"]>(() => Promise.resolve({ matters: [] })),
    searchLibrary: vi.fn<ApiClient["searchLibrary"]>(() => Promise.resolve({ results: [] })),
    getLibraryDoc: vi.fn<ApiClient["getLibraryDoc"]>(() => Promise.reject(new Error("unused"))),
    listThreads: vi.fn<ApiClient["listThreads"]>(() => Promise.resolve({ threads: [] })),
    getThread: vi.fn<ApiClient["getThread"]>(() => Promise.reject(new Error("unused"))),
    deleteThread: vi.fn<ApiClient["deleteThread"]>(() => Promise.resolve()),
    updateSuggestion: vi.fn<ApiClient["updateSuggestion"]>(() => Promise.resolve()),
    getGitHubAuth: vi.fn<ApiClient["getGitHubAuth"]>(() =>
      Promise.resolve({ state: "signed_in", login: "ada-counsel", saved: true }),
    ),
    startGitHubSignIn: vi.fn<ApiClient["startGitHubSignIn"]>(() => Promise.reject(new Error("unused"))),
    cancelGitHubSignIn: vi.fn<ApiClient["cancelGitHubSignIn"]>(() => Promise.resolve({ state: "signed_out" })),
    signOutGitHub: vi.fn<ApiClient["signOutGitHub"]>(() => Promise.resolve({ state: "signed_out" })),
  } satisfies ApiClient;
  return { api, feed };
}

/**
 * The pane's agent prefs store for App-level tests, in memory: under Node 25, Vitest's global `localStorage` is Node's
 * own (which warns and doesn't work), not jsdom's.
 */
export function memoryStore(): KeyValueStore {
  const values = new Map<string, string>();
  return {
    get: (key) => values.get(key),
    set: (key, value) => {
      values.set(key, value);
    },
  };
}

/** A fake-mode Word host whose document and editor are both `document`. */
export function fakeHost(document: FakeWordDocument): HostContext {
  return {
    mode: "fake",
    caps,
    document,
    editor: document,
    queue: new WriteQueue(),
    theme: "light",
    settings: createMemoryDocumentSettings(),
  };
}

/**
 * A thread store over a fake API whose runs the test feeds (`feed(runId)`), and the real fake Word document as both
 * the document and the editor (the Northwind MSA unless `document` is given). With `runner`, each run asks for the
 * runner it returns.
 */
export function setupThread(
  opts: { scenario?: string; document?: FakeWordDocument; runner?: () => RunnerSettings } = {},
) {
  const { api, feed } = fakeService();
  const document = opts.document ?? createFakeWordDocument(northwindMsa);
  const host = fakeHost(document);
  const frames = manualFrames();
  const store = createThreadStore({ api, host, scenario: opts.scenario, runner: opts.runner, raf: frames.raf });
  /** The AbortSignal the store passed to `streamEvents` for its nth run. */
  const streamSignal = (n = 0) => {
    const call = api.streamEvents.mock.calls[n];
    if (call === undefined) throw new Error(`streamEvents was not called ${n + 1} times`);
    return call[1].signal;
  };
  /** The nth run (the last by default). */
  const run = (n = -1) => {
    const found = store.getState().runs.at(n);
    if (found === undefined) throw new Error(`No run ${n}`);
    return found;
  };
  return { api, feed, document, host, frames, store, streamSignal, run };
}
