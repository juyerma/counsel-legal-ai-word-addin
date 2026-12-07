import { applyOps, diffWords, rebaseOps, type SnapshotParagraph, type WordSnapshot } from "@counsel/shared";
import type { CitationOutcome, WordDocumentPort } from "../word/documentPort";
import {
  claimChanges,
  isParagraphTarget,
  keyCountsOf,
  planHighlight,
  planTarget,
  textAfterRecords,
  textBeforeRecords,
  toRejectReport,
  unambiguousRecords,
  type AppliedRecord,
  type ApplyResult,
  type ChangeFingerprint,
  type RejectOutcome,
  type WordEditorPort,
} from "../word/editor/editorPort";
import type { RangeOp } from "../word/editor/rangePlan";
import { headingLevel } from "../word/outline";
import { refindMissing, type ParagraphWant } from "../word/refind";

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

/**
 * An in-memory `WordDocumentPort` and `WordEditorPort` over a plain paragraph list; it never touches Office.js. Its
 * `apply` decides as Word's editor does (conflict, locked, not placed) and records the tracked changes and comments
 * it makes, for tests to inspect. `rejectRun` decides which records it may touch and keeps comments with replies as
 * Word's editor does, and always restores the text (as on Mac); `highlight` records the texts it would highlight.
 * Like Word's editor, `apply`, `rejectRun` and `highlight` find a paragraph whose pid is gone by its text.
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
  comments(pid: string): { id: string; text: string; replies?: string[] }[];
  /** Simulates the lawyer replying to a comment. Throws on an unknown comment id. */
  replyToComment(commentId: string, text: string): void;
  /** The texts `highlight` marked since `clearHighlights` last ran, in order. */
  highlights(): string[];
  /**
   * Simulates reopening the document with every paragraph's id changed: each gets the pid `${pid}~r<n>`, where n
   * counts renumbers (1 for the first), and keeps its text, tracked changes and comments.
   */
  renumber(): void;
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

/** `doc` is copied, so edits never reach the caller's object (or a shared fixture). */
export function createFakeWordDocument(doc: FakeDocument, opts: { latencyMs?: number } = {}): FakeWordDocument {
  const latencyMs = opts.latencyMs ?? 0;
  const paragraphs: FakeParagraph[] = doc.paragraphs.map((p) => ({ ...p }));
  let selection = new Set<string>();
  let lastSelected: FakeWordDocument["lastSelected"] = null;
  const changes = new Map<string, ChangeFingerprint[]>();
  const comments = new Map<string, { id: string; text: string; replies?: string[] }[]>();
  let commentCount = 0;
  let highlighted: string[] = [];
  let renumbers = 0;

  const find = (pid: string) => paragraphs.find((p) => p.pid === pid);
  const existing = (pid: string): FakeParagraph => {
    const p = find(pid);
    if (!p) throw new Error(`No paragraph with pid ${pid}`);
    return p;
  };
  const selectedParagraphs = () => paragraphs.filter((p) => selection.has(p.pid));
  /**
   * Each wanted paragraph by its pid, else by its text, as Word's editor locates them: a paragraph another want
   * names is `"ambiguous"`; one found nowhere is absent. For a pid wanted more than once, its first want counts.
   */
  const locate = (wants: ParagraphWant[]): Map<string, FakeParagraph | "ambiguous"> => {
    const byPid = new Map<string, ParagraphWant>();
    for (const want of wants) if (!byPid.has(want.pid)) byPid.set(want.pid, want);
    const located = new Map<string, FakeParagraph | "ambiguous">();
    const missing: (ParagraphWant & { text: string })[] = [];
    for (const { pid, text, ordinal } of byPid.values()) {
      const p = find(pid);
      if (p) located.set(pid, p);
      else if (text !== undefined) missing.push({ pid, text, ordinal });
    }
    if (missing.length === 0) return located;
    const listed = paragraphs.map((p, ordinal) => ({ key: p.pid, text: p.text, ordinal }));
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
    },

    deleteParagraph(pid) {
      paragraphs.splice(paragraphs.indexOf(existing(pid)), 1);
    },

    paragraphText: (pid) => existing(pid).text,

    trackedChanges: (pid) => [...(changes.get(existing(pid).pid) ?? [])],

    comments: (pid) => (comments.get(existing(pid).pid) ?? []).map((c) => ({ ...c })),

    replyToComment(commentId, text) {
      const comment = [...comments.values()].flat().find((c) => c.id === commentId);
      if (!comment) throw new Error(`No comment with id ${commentId}`);
      comment.replies = [...(comment.replies ?? []), text];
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
    },

    apply: (targets) =>
      call(() => {
        const located = locate(targetWants(targets));
        return targets.map((target): ApplyResult => {
          const { suggestionId } = target;
          const p = located.get(target.pid);
          if (p === undefined || p === "ambiguous") return { suggestionId, status: "conflict" };
          // The id it has now, which differs from the target's when it was found by its text.
          const { pid } = p;
          if (p.lockedControl === true) return { suggestionId, status: "blocked", reason: "locked" };
          // The fake doesn't write paragraph targets yet; they can be copied.
          if (isParagraphTarget(target)) return { suggestionId, status: "failed", reason: "not_placed" };
          const plan = planTarget(target, p.text);
          if (plan.kind === "conflict") return { suggestionId, status: "conflict" };
          if (plan.kind === "not_placed") return { suggestionId, status: "failed", reason: "not_placed" };

          const preText = p.text;
          p.text = applyOps(preText, plan.ops);
          const fingerprints = target.kind === "flag" ? [] : plan.rangeOps.flatMap(changesOf);
          const after = [...(changes.get(pid) ?? []), ...fingerprints];
          changes.set(pid, after);
          const commentIds: string[] = [];
          if (target.comment !== undefined) {
            const comment = { id: `c${++commentCount}`, text: target.comment };
            comments.set(pid, [...(comments.get(pid) ?? []), comment]);
            commentIds.push(comment.id);
          }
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
              commentIds,
              preText,
              postText: p.text,
              keyCounts: keyCountsOf(fingerprints, after),
            },
          };
        });
      }),

    rejectRun: (records) =>
      call(() => {
        const outcomes = records.map((): RejectOutcome => "leftAlone");
        const kept = records.map(() => false);
        const pids = [...new Set(records.map((r) => r.pid))];
        const recordsOf = (pid: string) => records.filter((r) => r.pid === pid);
        const located = locate(pids.map((pid) => ({ pid, text: textAfterRecords(recordsOf(pid)) })));
        for (const wanted of pids) {
          const p = located.get(wanted);
          if (p === undefined || p === "ambiguous" || p.lockedControl === true) continue;
          const { pid } = p;
          const list = changes.get(pid) ?? [];
          const mine = recordsOf(wanted);
          const clear = new Set(unambiguousRecords(list, mine));
          const used = new Set<number>();
          // The records it rejects, with the indexes into `list` of the changes each claimed.
          const claims = new Map<AppliedRecord, number[]>();
          for (const record of mine) {
            const claimed = clear.has(record) ? claimChanges(list, record.fingerprints, used) : undefined;
            if (claimed === undefined) continue;
            for (const k of claimed) used.add(k);
            claims.set(record, claimed);
          }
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
          // Deleting a comment deletes its replies, which the lawyer wrote: a comment with any is kept.
          const replied = (c: { id: string; replies?: string[] }) => ids.has(c.id) && (c.replies?.length ?? 0) > 0;
          const keptComments = (comments.get(pid) ?? []).filter((c) => !ids.has(c.id) || replied(c));
          const keptChanges = list.filter((_, k) => !rejected.has(k));
          changes.set(pid, keptChanges);
          comments.set(pid, keptComments);
          for (const record of claims.keys()) {
            const index = records.indexOf(record);
            outcomes[index] = "restored";
            kept[index] = keptComments.some((c) => record.commentIds.includes(c.id));
          }
        }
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

    selectCitation: (pid, quote) =>
      call((): CitationOutcome => {
        const p = find(pid);
        if (!p) return "missing";
        if (quote.length > 0 && p.text.includes(quote)) {
          lastSelected = { pid, quote };
          return "selected";
        }
        // The quote is gone: show the whole paragraph instead.
        lastSelected = { pid, quote: null };
        return quote.length === 0 ? "selected" : "textChanged";
      }),
  };
}
