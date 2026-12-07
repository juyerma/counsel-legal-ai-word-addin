import { applyOps, diffWords, rebaseOps, type SnapshotParagraph, type WordSnapshot } from "@counsel/shared";
import type { DocumentSettingsPort } from "../settings/documentSettings";
import type { CitationOutcome, WordDocumentPort } from "../word/documentPort";
import {
  claimChanges,
  holdsLineBreak,
  isParagraphTarget,
  keyCountsOf,
  ordinalFor,
  planHighlight,
  planTarget,
  textBeforeRecords,
  toRejectReport,
  unambiguousRecords,
  wantForRecords,
  type AppliedRecord,
  type ApplyResult,
  type ChangeFingerprint,
  type ParagraphTarget,
  type RejectOutcome,
  type TextTarget,
  type WordEditorPort,
} from "../word/editor/editorPort";
import {
  INSERT_SCAN,
  paragraphApplied,
  removedByReject,
  removesOthersComments,
} from "../word/editor/paragraphEdits";
import type { RangeOp } from "../word/editor/rangePlan";
import { headingLevel } from "../word/outline";
import { canRefind, refindMissing, type ParagraphWant } from "../word/refind";
import { escapeWordSearch, WORD_SEARCH_MAX } from "../word/searchEscape";

export type FakeParagraph = {
  pid: string;
  text: string;
  styleBuiltIn?: string;
  /** Present only for list items. */
  listLevel?: number;
  listString?: string;
  tableNesting?: number;
  /** The paragraph holds tracked changes (the snapshot's `flags.trackedChanges`). */
  trackedChanges?: boolean;
  /** The paragraph sits in a content control that can't be edited (the snapshot's `flags.lockedControl`). */
  lockedControl?: boolean;
};
export type FakeDocument = { paragraphs: FakeParagraph[] };
export type FakeComment = { id: string; text: string; replies?: string[] };

/**
 * Everything the fake document keeps, as plain data: what a saved document holds, so a fake made from it behaves
 * like the document reopened. `commentCount`, `renumbers` and `inserts` count the comments, renumbers and inserted
 * paragraphs so far, so new ids never repeat one; `settings` are the document's settings. `parseFakeState`
 * (`fakeState.ts`) reads one back.
 */
export type FakeState = {
  paragraphs: FakeParagraph[];
  changes: [pid: string, changes: ChangeFingerprint[]][];
  comments: [pid: string, comments: FakeComment[]][];
  commentCount: number;
  renumbers: number;
  inserts: number;
  settings: Record<string, string>;
};

/**
 * An in-memory `WordDocumentPort` and `WordEditorPort` over a plain paragraph list; it never touches Office.js. Its
 * `apply` decides as Word's editor does (conflict, locked, not placed), and records the tracked changes and comments
 * it makes, for tests to inspect. An inserted paragraph gets the pid `${anchorPid}+<n>`, where n counts the
 * paragraphs this document has inserted; a deleted one stays, reading `""`. `rejectRun` decides which records it may
 * touch and keeps comments with replies as Word's editor does, removes an inserted paragraph, and always restores
 * the text (as on Mac); `highlight` records the texts it would highlight. Like Word's editor and document, `apply`,
 * `rejectRun`, `highlight` and `selectCitation` find a paragraph whose pid is gone by its text, or one it deleted by
 * its `Deleted` changes' text; a citation without text to find it by is selected where its quote is the only match.
 * Every change to the document, its comments or its settings is reported to `onChange` with the new `state()`.
 */
export interface FakeWordDocument extends WordDocumentPort, WordEditorPort {
  /** The last citation `selectCitation` showed: `quote` is null when it selected the whole paragraph. */
  readonly lastSelected: { pid: string; quote: string | null } | null;
  /**
   * Selects these paragraphs: the snapshot's `selectedPids` lists them in document order. `[]` (and the initial
   * state) is a collapsed caret, as is a selection with blank text. Throws on an unknown pid.
   */
  setSelection(pids: string[]): void;
  /** Simulates the lawyer editing a paragraph. Throws on an unknown pid. */
  replaceText(pid: string, text: string): void;
  /** Simulates the lawyer deleting a paragraph; later ordinals shift down. Throws on an unknown pid. */
  deleteParagraph(pid: string): void;
  /** The paragraph's text. Throws on an unknown pid. */
  paragraphText(pid: string): string;
  /** The tracked changes `apply` made in the paragraph, in the order it made them. Throws on an unknown pid. */
  trackedChanges(pid: string): ChangeFingerprint[];
  /** The comments `apply` inserted on the paragraph, with the lawyer's replies if any. Throws on an unknown pid. */
  comments(pid: string): FakeComment[];
  /** Simulates the lawyer replying to a comment. Throws on an unknown comment id. */
  replyToComment(commentId: string, text: string): void;
  /** The texts `highlight` marked since `clearHighlights` last ran, in order. */
  highlights(): string[];
  /**
   * Simulates reopening the document with every paragraph's id changed: each gets the pid `${pid}~r<n>`, where n
   * counts renumbers (1 for the first), and keeps its text, tracked changes and comments.
   */
  renumber(): void;
  /** The document's settings, kept in its state. */
  readonly settings: DocumentSettingsPort;
  /** A copy of everything the document keeps, to make it again from (`createFakeWordDocument`'s `state`). */
  state(): FakeState;
}

/** Like the Office implementation, the Normal style is left out. `tracked`: `apply` made changes in it. */
function toSnapshotParagraph(p: FakeParagraph, ordinal: number, tracked: boolean): SnapshotParagraph {
  const heading = headingLevel(p.styleBuiltIn, undefined);
  return {
    pid: p.pid,
    ordinal,
    text: p.text,
    ...(p.styleBuiltIn !== undefined && p.styleBuiltIn !== "Normal" ? { style: p.styleBuiltIn } : {}),
    ...(heading === undefined ? {} : { headingLevel: heading + 1 }),
    ...(p.listLevel !== undefined ? { listString: p.listString ?? "", listLevel: p.listLevel } : {}),
    inTable: (p.tableNesting ?? 0) > 0,
    flags: { trackedChanges: p.trackedChanges === true || tracked, lockedControl: p.lockedControl === true },
  };
}

/** The tracked changes Word records for a range op: the searched text deleted and the new text added. */
function changesOf(op: RangeOp): ChangeFingerprint[] {
  const added: ChangeFingerprint[] = op.insert === "" ? [] : [{ type: "Added", text: op.insert }];
  if (op.kind !== "replace") return added;
  return op.insert === op.search ? [] : [{ type: "Deleted", text: op.search }, ...added];
}

/**
 * Undoes `records` on `text`, which the lawyer has edited since they were applied, in whatever order they can be
 * undone. `stuck` are those that can't be: Word would no longer match the fingerprints of a change the lawyer's
 * edit touches, so they are left alone.
 */
function undoOnEditedText(text: string, records: AppliedRecord[]): { text: string; stuck: AppliedRecord[] } {
  let stuck = [...records];
  for (let progress = true; progress; ) {
    progress = false;
    for (const record of stuck) {
      const undo = rebaseOps(record.postText, text, diffWords(record.postText, record.preText));
      if (!undo.ok) continue;
      text = applyOps(text, undo.ops);
      stuck = stuck.filter((r) => r !== record);
      progress = true;
    }
  }
  return { text, stuck };
}

const delay = (ms: number) => new Promise<void>((resolve) => setTimeout(resolve, ms));

type InsertTarget = Extract<ParagraphTarget, { kind: "insertParagraph" }>;
type DeleteTarget = Extract<ParagraphTarget, { kind: "deleteParagraph" }>;
/** A target's paragraph as `locate` found it: `"ambiguous"` or absent is a conflict. */
type Located = FakeParagraph | "ambiguous" | undefined;

const inTable = (p: FakeParagraph | undefined) => (p?.tableNesting ?? 0) > 0;

/**
 * `doc` is copied, so edits never reach the caller's object (or a shared fixture). With `state`, the document is
 * made from a copy of it instead, as that document reopened. `onChange` hears the new state after every change.
 */
export function createFakeWordDocument(
  doc: FakeDocument,
  opts: { latencyMs?: number; state?: FakeState; onChange?: (state: FakeState) => void } = {},
): FakeWordDocument {
  const latencyMs = opts.latencyMs ?? 0;
  const saved = opts.state === undefined ? undefined : structuredClone(opts.state);
  const paragraphs: FakeParagraph[] = saved?.paragraphs ?? doc.paragraphs.map((p) => ({ ...p }));
  let selection = new Set<string>();
  let lastSelected: FakeWordDocument["lastSelected"] = null;
  const changes = new Map<string, ChangeFingerprint[]>(saved?.changes);
  const comments = new Map<string, FakeComment[]>(saved?.comments);
  let commentCount = saved?.commentCount ?? 0;
  let highlighted: string[] = [];
  let renumbers = saved?.renumbers ?? 0;
  let inserts = saved?.inserts ?? 0;
  const settingValues = new Map(Object.entries(saved?.settings ?? {}));

  const state = (): FakeState =>
    structuredClone({
      paragraphs,
      changes: [...changes],
      comments: [...comments],
      commentCount,
      renumbers,
      inserts,
      settings: Object.fromEntries(settingValues),
    });
  const changed = () => opts.onChange?.(state());

  const find = (pid: string) => paragraphs.find((p) => p.pid === pid);
  const existing = (pid: string): FakeParagraph => {
    const p = find(pid);
    if (!p) throw new Error(`No paragraph with pid ${pid}`);
    return p;
  };
  const selectedParagraphs = () => paragraphs.filter((p) => selection.has(p.pid));
  /**
   * The text a paragraph reading `""` reads with the text marked as deleted: its `Deleted` changes' texts, in order
   * (deleting a whole paragraph keeps its old text as one).
   */
  const deletedTextOf = (pid: string): string =>
    (changes.get(pid) ?? [])
      .filter((c) => c.type === "Deleted")
      .map((c) => c.text)
      .join("");
  /**
   * Each wanted paragraph by its pid, else by its text or, for one Counsel deleted, by its deleted text, as Word's
   * editor locates them: a paragraph another want names is `"ambiguous"`; one found nowhere is absent. For a pid
   * wanted more than once, its first want counts.
   */
  const locate = (wants: ParagraphWant[]): Map<string, FakeParagraph | "ambiguous"> => {
    const byPid = new Map<string, ParagraphWant>();
    for (const want of wants) if (!byPid.has(want.pid)) byPid.set(want.pid, want);
    const located = new Map<string, FakeParagraph | "ambiguous">();
    const missing: ParagraphWant[] = [];
    for (const want of byPid.values()) {
      const p = find(want.pid);
      if (p) located.set(want.pid, p);
      else if (canRefind(want)) missing.push(want);
    }
    if (missing.length === 0) return located;
    const listed = paragraphs.map((p, ordinal) => ({
      key: p.pid,
      text: p.text,
      ordinal,
      ...(p.text === "" ? { deletedText: deletedTextOf(p.pid) } : {}),
    }));
    for (const [pid, r] of refindMissing(listed, missing, new Set(located.keys()))) {
      located.set(pid, r.kind === "found" ? existing(r.key) : "ambiguous");
    }
    return located;
  };
  const targetWants = (targets: { pid: string; baseText: string; ordinal?: number }[]): ParagraphWant[] =>
    targets.map(({ pid, baseText, ordinal }) => ({ pid, text: baseText, ordinal }));
  /** Runs `fn` against the document as it is after the simulated latency. */
  const call = async <T>(fn: () => T): Promise<T> => {
    if (latencyMs > 0) await delay(latencyMs);
    return fn();
  };
  /** Comments `text`, if any, on the paragraph; the ids of the comments added. */
  const addComment = (pid: string, text: string | undefined): string[] => {
    if (text === undefined) return [];
    const comment = { id: `c${++commentCount}`, text };
    comments.set(pid, [...(comments.get(pid) ?? []), comment]);
    return [comment.id];
  };

  const applyText = (target: TextTarget, p: Located): ApplyResult => {
    const { suggestionId } = target;
    if (p === undefined || p === "ambiguous") return { suggestionId, status: "conflict" };
    // The id it has now, which differs from the target's when it was found by its text.
    const { pid } = p;
    if (p.lockedControl === true) return { suggestionId, status: "blocked", reason: "locked" };
    const plan = planTarget(target, p.text);
    if (plan.kind === "conflict") return { suggestionId, status: "conflict" };
    if (plan.kind === "not_placed") return { suggestionId, status: "failed", reason: "not_placed" };

    const preText = p.text;
    p.text = applyOps(preText, plan.ops);
    const fingerprints = target.kind === "flag" ? [] : plan.rangeOps.flatMap(changesOf);
    const after = [...(changes.get(pid) ?? []), ...fingerprints];
    changes.set(pid, after);
    return {
      suggestionId,
      status: "applied",
      verified: true,
      appliedOps: plan.ops,
      record: {
        kind: "text",
        suggestionId,
        pid,
        fingerprints,
        commentIds: addComment(pid, target.comment),
        preText,
        postText: p.text,
        keyCounts: keyCountsOf(fingerprints, after),
      },
    };
  };

  /**
   * Inserts a paragraph next to the anchor as Word's editor does, taking the anchor's style and list level. A later
   * insert after the same anchor in one call goes after the one before it (`insertedAfter`: target pid → the
   * paragraph this call last inserted after it), so suggestions keep their order.
   */
  const applyInsert = (
    target: InsertTarget,
    anchor: Located,
    insertedAfter: Map<string, FakeParagraph>,
  ): ApplyResult => {
    const { suggestionId } = target;
    if (holdsLineBreak(target.text)) return { suggestionId, status: "failed", reason: "not_placed" };
    if (anchor === undefined || anchor === "ambiguous") return { suggestionId, status: "conflict" };
    // An insert writes over nobody's text: an anchor found by its id may have changed; one found again by its text
    // must still read it.
    if (anchor.pid !== target.pid && anchor.text !== target.baseText) return { suggestionId, status: "conflict" };
    if (anchor.lockedControl === true) return { suggestionId, status: "blocked", reason: "locked" };
    const after = target.position === "after";
    const at = paragraphs.indexOf(anchor);
    const index = after ? paragraphs.indexOf(insertedAfter.get(target.pid) ?? anchor) + 1 : at;
    const neighbour = paragraphs[after ? index : at - 1];
    if ((after && neighbour === undefined) || inTable(anchor) || inTable(neighbour)) {
      return { suggestionId, status: "failed", reason: "not_placed" };
    }
    if (after && neighbour?.lockedControl === true) return { suggestionId, status: "blocked", reason: "locked" };
    // An earlier apply of it landed, though its status may have been lost: never a second copy.
    const near = after
      ? paragraphs.slice(at + 1, at + 1 + INSERT_SCAN)
      : paragraphs.slice(Math.max(0, at - INSERT_SCAN), at);
    if (near.some((p) => p.text === target.text)) return { suggestionId, status: "conflict" };

    const created: FakeParagraph = {
      pid: `${anchor.pid}+${++inserts}`,
      text: target.text,
      ...(anchor.styleBuiltIn === undefined ? {} : { styleBuiltIn: anchor.styleBuiltIn }),
      ...(anchor.listLevel === undefined ? {} : { listLevel: anchor.listLevel }),
    };
    paragraphs.splice(index, 0, created);
    if (after) insertedAfter.set(target.pid, created);
    const fingerprints: ChangeFingerprint[] = [{ type: "Added", text: target.text }];
    changes.set(created.pid, [...fingerprints]);
    const commentIds = addComment(created.pid, target.comment);
    return paragraphApplied(target, true, created.pid, { fingerprints, commentIds, changes: fingerprints });
  };

  /**
   * Selects `quote` where it is the body's only match, as Word's document does for a citation whose paragraph is
   * gone; `missing` when it has none or several, or is longer than Word searches.
   */
  const selectOnlyMatch = (quote: string): CitationOutcome => {
    if (quote.length === 0 || escapeWordSearch(quote).length > WORD_SEARCH_MAX) return "missing";
    const hits = paragraphs.flatMap((p) => {
      const found: FakeParagraph[] = [];
      for (let at = p.text.indexOf(quote); at >= 0; at = p.text.indexOf(quote, at + quote.length)) found.push(p);
      return found;
    });
    const [only] = hits;
    if (only === undefined || hits.length > 1) return "missing";
    lastSelected = { pid: only.pid, quote };
    return "selected";
  };

  /** Deletes a paragraph as a tracked change: it stays, reading `""`, and its old text is a `Deleted` change. */
  const applyDelete = (target: DeleteTarget, p: Located): ApplyResult => {
    const { suggestionId } = target;
    if (p === undefined || p === "ambiguous" || p.text !== target.baseText) return { suggestionId, status: "conflict" };
    if (p.lockedControl === true) return { suggestionId, status: "blocked", reason: "locked" };
    if (inTable(p)) return { suggestionId, status: "failed", reason: "not_placed" };
    p.text = "";
    const fingerprints: ChangeFingerprint[] = [{ type: "Deleted", text: target.baseText }];
    const after = [...(changes.get(p.pid) ?? []), ...fingerprints];
    changes.set(p.pid, after);
    const commentIds = addComment(p.pid, target.comment);
    return paragraphApplied(target, true, p.pid, { fingerprints, commentIds, changes: after });
  };

  return {
    get lastSelected() {
      return lastSelected;
    },

    setSelection(pids) {
      for (const pid of pids) existing(pid);
      selection = new Set(pids);
    },

    replaceText(pid, text) {
      existing(pid).text = text;
      changed();
    },

    deleteParagraph(pid) {
      paragraphs.splice(paragraphs.indexOf(existing(pid)), 1);
      changed();
    },

    paragraphText: (pid) => existing(pid).text,

    trackedChanges: (pid) => [...(changes.get(existing(pid).pid) ?? [])],

    comments: (pid) => (comments.get(existing(pid).pid) ?? []).map((c) => ({ ...c })),

    replyToComment(commentId, text) {
      const comment = [...comments.values()].flat().find((c) => c.id === commentId);
      if (!comment) throw new Error(`No comment with id ${commentId}`);
      comment.replies = [...(comment.replies ?? []), text];
      changed();
    },

    highlights: () => [...highlighted],

    renumber() {
      const n = ++renumbers;
      const next = (pid: string) => `${pid}~r${n}`;
      // Bookkeeping for a deleted paragraph is dropped.
      const rekey = <T>(map: Map<string, T>) => {
        const entries = [...map].filter(([pid]) => find(pid) !== undefined);
        map.clear();
        for (const [pid, value] of entries) map.set(next(pid), value);
      };
      rekey(changes);
      rekey(comments);
      selection = new Set([...selection].map(next));
      for (const p of paragraphs) p.pid = next(p.pid);
      changed();
    },

    settings: {
      get: (key) => settingValues.get(key),
      set(key, value) {
        if (value === undefined) settingValues.delete(key);
        else settingValues.set(key, value);
        changed();
        return Promise.resolve();
      },
    },

    state,

    apply: (targets) =>
      call(() => {
        const located = locate(targetWants(targets));
        const results: ApplyResult[] = [];
        // As in Word's editor: the call's text targets first, then each paragraph target, in input order.
        targets.forEach((target, i) => {
          if (!isParagraphTarget(target)) results[i] = applyText(target, located.get(target.pid));
        });
        const insertedAfter = new Map<string, FakeParagraph>();
        targets.forEach((target, i) => {
          const p = located.get(target.pid);
          if (target.kind === "insertParagraph") results[i] = applyInsert(target, p, insertedAfter);
          else if (target.kind === "deleteParagraph") results[i] = applyDelete(target, p);
        });
        changed();
        return results;
      }),

    rejectRun: (records) =>
      call(() => {
        const outcomes = records.map((): RejectOutcome => "leftAlone");
        const kept = records.map(() => false);
        const pids = [...new Set(records.map((r) => r.pid))];
        const recordsOf = (pid: string) => records.filter((r) => r.pid === pid);
        const located = locate(
          pids.map((pid) => ({ pid, ...wantForRecords(recordsOf(pid)), ...ordinalFor(recordsOf(pid)) })),
        );
        for (const wanted of pids) {
          const p = located.get(wanted);
          if (p === undefined || p === "ambiguous" || p.lockedControl === true) continue;
          const { pid } = p;
          const list = changes.get(pid) ?? [];
          const onIt = comments.get(pid) ?? [];
          // Deleting a comment deletes its replies, which the lawyer wrote: a comment with any is kept.
          const replied = (id: string) => onIt.some((c) => c.id === id && (c.replies?.length ?? 0) > 0);
          const mine = recordsOf(wanted);
          const clear = new Set(unambiguousRecords(list, mine));
          const used = new Set<number>();
          // The records it rejects, with the indexes into `list` of the changes each claimed.
          const claims = new Map<AppliedRecord, number[]>();
          for (const record of mine) {
            if (removesOthersComments(record, onIt.map((c) => c.id))) continue;
            const claimed = clear.has(record) ? claimChanges(list, record.fingerprints, used) : undefined;
            if (claimed === undefined) continue;
            for (const k of claimed) used.add(k);
            // Rejecting its insertion would remove the paragraph with a replied comment: it is left alone.
            if (removedByReject(record) && record.commentIds.some(replied)) kept[records.indexOf(record)] = true;
            else claims.set(record, claimed);
          }
          if (claims.size === 0) continue;
          if ([...claims.keys()].some(removedByReject)) {
            // Rejecting its insertion removes the paragraph, with its changes and comments.
            paragraphs.splice(paragraphs.indexOf(p), 1);
            changes.delete(pid);
            comments.delete(pid);
            selection.delete(pid);
          } else {
            const before = textBeforeRecords(p.text, [...claims.keys()]);
            if (before !== undefined) {
              p.text = before;
            } else {
              const undone = undoOnEditedText(p.text, [...claims.keys()]);
              p.text = undone.text;
              for (const record of undone.stuck) claims.delete(record);
            }
            const rejected = new Set([...claims.values()].flat());
            const ids = new Set([...claims.keys()].flatMap((record) => record.commentIds));
            changes.set(pid, list.filter((_, k) => !rejected.has(k)));
            comments.set(pid, onIt.filter((c) => !ids.has(c.id) || replied(c.id)));
          }
          for (const record of claims.keys()) {
            const index = records.indexOf(record);
            outcomes[index] = "restored";
            kept[index] = record.commentIds.some(replied);
          }
        }
        changed();
        return toRejectReport(records, outcomes, kept);
      }),

    highlight: (targets) =>
      call(() => {
        const located = locate(targetWants(targets));
        for (const target of targets) {
          const p = located.get(target.pid);
          if (p === undefined || p === "ambiguous" || p.text !== target.baseText) continue;
          highlighted.push(...(planHighlight(target) ?? []).map((range) => range.search));
        }
      }),

    clearHighlights: () =>
      call(() => {
        highlighted = [];
      }),

    captureSnapshot: () =>
      call((): WordSnapshot => {
        const selected = selectedParagraphs();
        // Like Word, a selection with blank text counts as a caret.
        const blank = selected.every((p) => p.text.trim() === "");
        return {
          kind: "word",
          paragraphs: paragraphs.map((p, i) => toSnapshotParagraph(p, i, (changes.get(p.pid)?.length ?? 0) > 0)),
          selectedPids: blank ? [] : selected.map((p) => p.pid),
        };
      }),

    selectCitation: (pid, quote, want) =>
      call((): CitationOutcome => {
        const p = locate([{ pid, ...want }]).get(pid);
        if (p === undefined || p === "ambiguous") return want === undefined ? selectOnlyMatch(quote) : "missing";
        if (quote.length > 0 && p.text.includes(quote)) {
          lastSelected = { pid: p.pid, quote };
          return "selected";
        }
        // The quote is gone: show the whole paragraph instead.
        lastSelected = { pid: p.pid, quote: null };
        return quote.length === 0 ? "selected" : "textChanged";
      }),
  };
}
