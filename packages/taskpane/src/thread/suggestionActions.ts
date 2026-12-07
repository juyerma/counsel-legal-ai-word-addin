import {
  wantForRecords,
  type ApplyResult,
  type ApplyTarget,
  type CitationOutcome,
  type HighlightTarget,
  type RefindBy,
  type RejectReport,
} from "@counsel/office-gateway";
import { applyOps, type Suggestion } from "@counsel/shared";
import type { StoreApi } from "zustand/vanilla";
import type { HostContext } from "../boot/boot";
import { copyText as clipboardCopyText } from "../platform/clipboard";
import { t } from "../strings/t";
import { highlightModeFor, highlightTargets, type HighlightFocus, type HighlightMode } from "./highlightPolicy";
import {
  mapRun,
  type RejectNotice,
  type SuggestionItem,
  type SuggestionStatus,
  type ThreadRun,
  type ThreadState,
} from "./threadStore";

export type SuggestionActions = {
  /** A `pending` or `conflict` suggestion becomes `discarded`. */
  discard(runLocalId: string, id: string): void;
  /** A `discarded` suggestion becomes `pending` again. */
  undoDiscard(runLocalId: string, id: string): void;
  /**
   * Writes the `pending` and `conflict` suggestions among `ids` into the document, in document order; any other is
   * ignored, so a second click while they are `applying` does nothing. An edit or a paragraph suggestion carries the
   * Counsel comment only `withComment`; a flag always does. `reanchor` moves edits onto text the lawyer changed. Never
   * rejects, and never leaves a suggestion `applying`.
   */
  apply(runLocalId: string, ids: string[], opts?: { withComment?: boolean; reanchor?: boolean }): Promise<void>;
  /** Applies every `pending` suggestion of the run, of every kind, in document order. */
  applyAll(runLocalId: string): Promise<void>;
  /**
   * Rejects the changes and comments of the run's `applied` suggestions. Never rejects: when Word fails, the
   * suggestions stay as they were and the run gets an `actionError` (some rejects may have landed if Word failed
   * mid-write and couldn't be re-read). Ignored while a reject of the run is in flight.
   */
  rejectRun(runLocalId: string): Promise<void>;
  /**
   * Selects the suggestion's target in Word: its quote, or once applied, in the paragraph it was written to, an
   * edit's inserted text, an inserted paragraph's text (its first 255 characters, as much as Word searches) or a
   * deleted paragraph whole. Once the paragraph's id is gone (after a reopen), it is found as Apply finds it: by the
   * text Counsel read (`baseText`), or once applied by the text the run's records left it (a deleted paragraph by its
   * deleted text), nearest the suggestion's ordinal. When that text is gone it selects the whole paragraph
   * (`textChanged`), or nothing when the paragraph can't be found (`missing`). Rejects when Word fails.
   */
  show(runLocalId: string, id: string): Promise<CitationOutcome>;
  /**
   * Copies an edit's paragraph as it would read once applied, a new paragraph's text, a deleted paragraph's text, or a
   * flag's rationale. Rejects when copying fails.
   */
  copy(runLocalId: string, id: string): Promise<void>;
  /** The suggestion the lawyer focused in the pane, if any; in `focused` highlight mode only its target is highlighted. */
  focus(runLocalId: string, id: string | undefined): void;
  /** Stops refreshing highlights (on unmount) and clears the ones it made. */
  dispose(): void;
};

export type SuggestionActionsDeps = {
  store: StoreApi<ThreadState>;
  host: HostContext;
  copyText?: (text: string) => Promise<void>;
  /** Defaults to the host platform's mode. */
  highlightMode?: HighlightMode;
};

/** How long highlights wait for the suggestions to settle before they are redrawn. */
export const HIGHLIGHT_DEBOUNCE_MS = 150;

const OFFICE_ERROR_KEY = "suggestion.failed.office_error";
const REJECT_FAILED_KEY = "suggestions.rejectFailed";
const REJECT_UNVERIFIED_KEY = "suggestion.rejectUnverified";
/** The longest text Word's search finds. */
const WORD_SEARCH_CHARS = 255;

type ItemPatch = Partial<SuggestionItem>;

/** The statuses a suggestion can be discarded or applied from. */
const OPEN: ReadonlySet<SuggestionStatus> = new Set(["pending", "conflict"]);
const DISCARDED: ReadonlySet<SuggestionStatus> = new Set(["discarded"]);

/** The suggestion's explanation: its rationale, or its title when it has none. */
const noteOf = (s: Suggestion): string =>
  s.rationale !== undefined && s.rationale.trim() !== "" ? s.rationale : s.title;

/** The Word comment for a suggestion: `Counsel: ` and its note, then the source it quotes on a line of its own. */
function commentOf(s: Suggestion): string {
  const note = noteOf(s);
  const source = s.sourceQuote;
  return source === undefined
    ? t("comment.text", { note })
    : t("comment.textWithSource", { note, title: source.title, quote: source.quote });
}

/** What a paragraph suggestion inserts; the contract requires it on an `insertParagraph`, so it is never missing. */
function paragraphOf(s: Suggestion): NonNullable<Suggestion["paragraph"]> {
  if (s.paragraph === undefined) throw new Error(`Suggestion ${s.id} has no paragraph to insert`);
  return s.paragraph;
}

function targetFor(s: Suggestion, opts: { withComment?: boolean; reanchor?: boolean }): ApplyTarget {
  const comment = commentOf(s);
  const { id: suggestionId, pid, baseText, ordinal } = s;
  const chosen = opts.withComment === true ? { comment } : {};
  switch (s.kind) {
    case "flag":
      return { kind: "flag", suggestionId, pid, baseText, ordinal, quote: s.quote, comment };
    case "edit": {
      const mode = opts.reanchor === true ? "reanchor" : "rebase";
      return { kind: "edit", suggestionId, pid, baseText, ordinal, ops: s.ops, mode, ...chosen };
    }
    case "insertParagraph": {
      const { position, text } = paragraphOf(s);
      return { kind: "insertParagraph", suggestionId, pid, baseText, ordinal, position, text, ...chosen };
    }
    case "deleteParagraph":
      return { kind: "deleteParagraph", suggestionId, pid, baseText, ordinal, ...chosen };
  }
}

/** Where Show selects, what, and how its paragraph is found once its id is gone (`want`). */
type ShowTarget = { pid: string; quote: string; want: RefindBy };

/** Where Show selects, and what: see `SuggestionActions.show`. `run` is the suggestion's run. */
function showTarget({ suggestion, status, record, appliedOps }: SuggestionItem, run: ThreadRun): ShowTarget {
  const { ordinal } = suggestion;
  const quoted = { pid: suggestion.pid, quote: suggestion.quote, want: { text: suggestion.baseText, ordinal } };
  if (status !== "applied") return quoted;
  const pid = record?.pid ?? suggestion.pid;
  // The text the run's records left in the paragraph it was written to; without a record, by its id alone.
  const records = run.suggestions.flatMap((item) =>
    item.status === "applied" && item.record !== undefined && item.record.pid === pid ? [item.record] : [],
  );
  const want = record === undefined ? {} : { ...wantForRecords(records), ordinal };
  switch (suggestion.kind) {
    case "flag":
      return { pid, quote: suggestion.quote, want };
    case "edit":
      return { pid, quote: appliedOps?.find((op) => op.insert.trim() !== "")?.insert ?? suggestion.quote, want };
    case "insertParagraph":
      // Only the record knows the new paragraph.
      return record === undefined
        ? quoted
        : { pid, quote: paragraphOf(suggestion).text.slice(0, WORD_SEARCH_CHARS), want };
    case "deleteParagraph":
      return { pid, quote: "", want };
  }
}

/** What Copy puts on the clipboard: see `SuggestionActions.copy`. */
function copiedText(s: Suggestion): string {
  switch (s.kind) {
    case "flag":
      return noteOf(s);
    case "edit":
      return applyOps(s.baseText, s.ops);
    case "insertParagraph":
      return paragraphOf(s).text;
    case "deleteParagraph":
      return s.baseText;
  }
}

/** What an apply result makes of its suggestion; no result means Word failed before it got to it. */
function resultPatch(result: ApplyResult | undefined): ItemPatch {
  if (result === undefined) return { status: "failed", messageKey: OFFICE_ERROR_KEY };
  switch (result.status) {
    case "applied": {
      const { verified, appliedOps, record } = result;
      return { status: "applied", verified, appliedOps, record, messageKey: undefined };
    }
    case "conflict":
      return { status: "conflict", messageKey: undefined };
    case "failed":
      return { status: "failed", messageKey: `suggestion.failed.${result.reason}` };
    case "blocked":
      return { status: "blocked", messageKey: `suggestion.blocked.${result.reason}` };
  }
}

/** Runs `fn` and ignores its failure: highlights are cosmetic and never block an action. */
async function cosmetic(fn: () => Promise<void>): Promise<void> {
  try {
    await fn();
  } catch {
    // Nothing to tell the lawyer: the suggestions themselves are unaffected.
  }
}

/**
 * The lawyer's actions on a thread's suggestions, through the host's Word editor; and the temporary highlights on
 * the targets of pending suggestions, redrawn (debounced) whenever that set changes and after every apply or
 * reject, but never while one is in flight.
 */
export function createSuggestionActions(deps: SuggestionActionsDeps): SuggestionActions {
  const { store, host } = deps;
  const copyText = deps.copyText ?? clipboardCopyText;
  const mode = deps.highlightMode ?? highlightModeFor(host.caps.platform);

  const runOf = (runLocalId: string) => store.getState().runs.find((run) => run.localId === runLocalId);
  const itemOf = (runLocalId: string, id: string) =>
    runOf(runLocalId)?.suggestions.find((item) => item.suggestion.id === id);

  /** Merges each suggestion's patch, and `runPatch` into the run. */
  const patchRun = (runLocalId: string, patches: ReadonlyMap<string, ItemPatch>, runPatch: Partial<ThreadRun> = {}) =>
    store.setState((state) => ({
      runs: mapRun(state.runs, runLocalId, ({ suggestions }) => ({
        ...runPatch,
        suggestions: suggestions.map((item) => {
          const patch = patches.get(item.suggestion.id);
          return patch === undefined ? item : { ...item, ...patch };
        }),
      })),
    }));

  // Applies and rejects in flight, across runs: highlights are document-wide, so none is redrawn while one runs.
  let inFlight = 0;
  const rejecting = new Set<string>();

  /** Counts an apply or reject in or out, and tells the store whether any is still in flight. */
  const track = (delta: 1 | -1) => {
    inFlight += delta;
    const busy = inFlight > 0;
    if (store.getState().actionsBusy !== busy) store.setState({ actionsBusy: busy });
  };

  let focus: HighlightFocus | undefined;
  /** The targets last handed to `highlight`, which the next refresh clears. */
  let highlighted: HighlightTarget[] = [];
  let wantedKey = "";
  let timer: ReturnType<typeof setTimeout> | undefined;
  let refreshing = false;
  let refreshAgain = false;
  let disposed = false;

  const wanted = () => highlightTargets(store.getState().runs, mode, focus);

  const refresh = async (): Promise<void> => {
    if (refreshing) {
      refreshAgain = true;
      return;
    }
    refreshing = true;
    try {
      do {
        refreshAgain = false;
        // An apply or reject in flight schedules a refresh when it ends.
        if (inFlight > 0 || disposed) return;
        const previous = highlighted;
        highlighted = [];
        if (previous.length > 0) await cosmetic(() => host.editor.clearHighlights(previous));
        if (inFlight > 0 || disposed) return;
        const { targets } = wanted();
        highlighted = targets;
        if (targets.length > 0) await cosmetic(() => host.editor.highlight(targets));
      } while (refreshAgain);
    } finally {
      refreshing = false;
    }
  };

  const schedule = () => {
    if (disposed) return;
    if (timer !== undefined) clearTimeout(timer);
    timer = setTimeout(() => {
      timer = undefined;
      void refresh();
    }, HIGHLIGHT_DEBOUNCE_MS);
  };

  /** Schedules a refresh when the set of targets to highlight changed. */
  const check = () => {
    const { key } = wanted();
    if (key === wantedKey) return;
    wantedKey = key;
    schedule();
  };

  const unsubscribe = store.subscribe(check);
  check();

  const setStatus = (runLocalId: string, id: string, from: ReadonlySet<SuggestionStatus>, to: SuggestionStatus) => {
    const item = itemOf(runLocalId, id);
    if (item === undefined || !from.has(item.status)) return;
    store.getState().patchSuggestion(runLocalId, id, { status: to });
  };

  const apply: SuggestionActions["apply"] = async (runLocalId, ids, opts = {}) => {
    const wantedIds = new Set(ids);
    const items = (runOf(runLocalId)?.suggestions ?? [])
      .filter((item) => wantedIds.has(item.suggestion.id) && OPEN.has(item.status))
      .sort((a, b) => a.suggestion.ordinal - b.suggestion.ordinal);
    if (items.length === 0) return;
    const chosen = items.map((item) => item.suggestion.id);
    patchRun(runLocalId, new Map(chosen.map((id) => [id, { status: "applying", messageKey: undefined }])));
    track(1);
    try {
      let results: ApplyResult[] | undefined;
      try {
        results = await host.editor.apply(items.map((item) => targetFor(item.suggestion, opts)));
      } catch {
        results = undefined;
      }
      const byId = new Map((results ?? []).map((result) => [result.suggestionId, result]));
      patchRun(
        runLocalId,
        new Map(chosen.map((id) => [id, resultPatch(byId.get(id))])),
        results === undefined ? {} : { actionError: undefined },
      );
    } finally {
      track(-1);
      schedule();
    }
  };

  return {
    discard: (runLocalId, id) => setStatus(runLocalId, id, OPEN, "discarded"),

    undoDiscard: (runLocalId, id) => setStatus(runLocalId, id, DISCARDED, "pending"),

    apply,

    applyAll(runLocalId) {
      const pending = (runOf(runLocalId)?.suggestions ?? []).filter((item) => item.status === "pending");
      return apply(
        runLocalId,
        pending.map((item) => item.suggestion.id),
      );
    },

    async rejectRun(runLocalId) {
      if (rejecting.has(runLocalId)) return;
      // Each with its suggestion's ordinal: once ids change, the nearest paragraph reading what the record left counts.
      const records = (runOf(runLocalId)?.suggestions ?? []).flatMap(({ status, record, suggestion }) =>
        status === "applied" && record !== undefined ? [{ ...record, ordinal: suggestion.ordinal }] : [],
      );
      if (records.length === 0) return;
      rejecting.add(runLocalId);
      track(1);
      try {
        let report: RejectReport;
        try {
          report = await host.editor.rejectRun(records);
        } catch {
          patchRun(runLocalId, new Map(), { actionError: { key: REJECT_FAILED_KEY } });
          return;
        }
        // Left-alone suggestions stay applied: their changes are still in the document.
        const sent = new Set(records.map((record) => record.suggestionId));
        const patches = new Map<string, ItemPatch>([
          ...report.restored.map((id): [string, ItemPatch] => [id, { status: "rejected", messageKey: undefined }]),
          ...report.unverified.map((id): [string, ItemPatch] => [
            id,
            { status: "rejected", messageKey: REJECT_UNVERIFIED_KEY },
          ]),
        ].filter(([id]) => sent.has(id)));
        const notice: RejectNotice = {
          leftAlone: report.leftAlone.length,
          unverified: report.unverified.length,
          commentsKept: report.commentsKept.length,
        };
        const clean = notice.leftAlone === 0 && notice.unverified === 0 && notice.commentsKept === 0;
        patchRun(runLocalId, patches, { actionError: undefined, rejectNotice: clean ? undefined : notice });
      } finally {
        rejecting.delete(runLocalId);
        track(-1);
        schedule();
      }
    },

    async show(runLocalId, id) {
      const run = runOf(runLocalId);
      const item = run?.suggestions.find((candidate) => candidate.suggestion.id === id);
      if (run === undefined || item === undefined) return "missing";
      const { pid, quote, want } = showTarget(item, run);
      return host.document.selectCitation(pid, quote, want);
    },

    async copy(runLocalId, id) {
      const item = itemOf(runLocalId, id);
      if (item === undefined) return;
      await copyText(copiedText(item.suggestion));
    },

    focus(runLocalId, id) {
      focus = id === undefined ? undefined : { runLocalId, id };
      check();
    },

    dispose() {
      if (disposed) return;
      disposed = true;
      unsubscribe();
      if (timer !== undefined) clearTimeout(timer);
      const previous = highlighted;
      highlighted = [];
      if (previous.length > 0) void cosmetic(() => host.editor.clearHighlights(previous));
    },
  };
}
