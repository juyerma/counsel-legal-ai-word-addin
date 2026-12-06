import type { TextOp } from "@counsel/shared";
import { decideFlag, decideOps, type ApplyMode } from "./decide";
import { planRangeOps, type RangeOp } from "./rangePlan";

/**
 * A suggestion to write. `baseText` is the paragraph text Counsel read; an edit's `ops` apply to it. `comment` is
 * inserted verbatim (the pane builds `Counsel: <rationale>`).
 */
export type ApplyTarget =
  | { kind: "edit"; suggestionId: string; pid: string; baseText: string; ops: TextOp[]; mode: ApplyMode; comment?: string }
  | { kind: "flag"; suggestionId: string; pid: string; baseText: string; quote: string; comment: string };

/** A tracked change Counsel made, matched by type and text when the run is rejected. */
export type ChangeFingerprint = { type: "Added" | "Deleted"; text: string };

/**
 * What an apply wrote to one paragraph: `preText` is the live text before writing and `postText` the canonical
 * text read back afterwards.
 */
export type AppliedRecord = {
  suggestionId: string;
  pid: string;
  fingerprints: ChangeFingerprint[];
  commentIds: string[];
  preText: string;
  postText: string;
};

/**
 * `appliedOps` are the ops written (after rebase or re-anchor). `verified` is false when the text read back isn't
 * `applyOps(preText, appliedOps)`, a comment can't be confirmed, or the write failed partway and the record holds
 * only what landed.
 */
export type ApplyResult =
  | { suggestionId: string; status: "applied"; verified: boolean; appliedOps: TextOp[]; record: AppliedRecord }
  | { suggestionId: string; status: "conflict" }
  | { suggestionId: string; status: "failed"; reason: "not_placed" | "office_error" }
  | { suggestionId: string; status: "blocked"; reason: "locked" | "read_only" };

/**
 * What Reject this run did, by suggestion id, in input order. `restored`: its changes were rejected and its
 * comments deleted, and the paragraph reads as before (or the lawyer has edited it since, so there is nothing to
 * compare). `unverified`: rejected, but the text read back isn't what it was before (the web doesn't always restore
 * it, probe). `leftAlone`: one of its changes is gone or changed (the paragraph too, or it is locked), so nothing of
 * it was touched.
 */
export type RejectReport = { restored: string[]; leftAlone: string[]; unverified: string[] };

/** A pending suggestion to highlight: the ranges of its `ops` on `baseText`, or its `quote` when it has no ops. */
export type HighlightTarget = { pid: string; baseText: string; ops: TextOp[]; quote: string };

/** Writes suggestions into the document as tracked changes and comments, rejects them, and highlights targets. */
export interface WordEditorPort {
  /** One result per target, in input order. */
  apply(targets: ApplyTarget[]): Promise<ApplyResult[]>;
  /**
   * In each record's paragraph, rejects the first unused tracked change matching each fingerprint and deletes the
   * record's comments. Never touches other tracked changes (the lawyer's or a co-author's) or the tracking mode.
   * Rejects with a `CounselError` when Word fails before anything was rejected.
   */
  rejectRun(records: AppliedRecord[]): Promise<RejectReport>;
  /**
   * Temporarily highlights each target whose paragraph text still equals its `baseText`; skips the rest. Does
   * nothing where `Range.highlight()` isn't available.
   */
  highlight(targets: HighlightTarget[]): Promise<void>;
  /** Removes temporary highlights from the whole body and from each target's ranges. */
  clearHighlights(targets: HighlightTarget[]): Promise<void>;
}

/**
 * What to write for a target against the paragraph's live text, decided the same way by every editor: the ops
 * (`[]` for a flag) and the Word ranges they need (for a flag, the quote's range). A flag whose quote is gone, or
 * an edit that can't be moved onto `live`, is a conflict; ranges Word's search can't reach are `not_placed`.
 */
export function planTarget(
  target: ApplyTarget,
  live: string,
): { kind: "write"; ops: TextOp[]; rangeOps: RangeOp[] } | { kind: "conflict" } | { kind: "not_placed" } {
  let ops: TextOp[];
  let rangeOps: RangeOp[] | undefined;
  if (target.kind === "flag") {
    if (decideFlag(live, target.quote) === "conflict") return { kind: "conflict" };
    const at = live.indexOf(target.quote);
    ops = [];
    rangeOps = planRangeOps(live, [{ start: at, end: at + target.quote.length, insert: target.quote }]);
  } else {
    const decision = decideOps({ baseText: target.baseText, live, ops: target.ops, mode: target.mode });
    if (decision.kind === "conflict") return { kind: "conflict" };
    ops = decision.ops;
    rangeOps = planRangeOps(live, ops);
  }
  return rangeOps === undefined ? { kind: "not_placed" } : { kind: "write", ops, rangeOps };
}

/** The `nth` (0-based) of Word's matches for `search` in a paragraph, as `planRangeOps` counts them. */
export type SearchRange = { search: string; nth: number };

/**
 * The ranges to highlight for a target, planned on its `baseText` as `apply` would plan them: its ops' ranges (an
 * insertion at the paragraph start has none), or its quote's first match. `undefined` when they can't be planned.
 */
export function planHighlight({ baseText, ops, quote }: HighlightTarget): SearchRange[] | undefined {
  let rangeOps: RangeOp[] | undefined;
  if (ops.length > 0) {
    rangeOps = planRangeOps(baseText, ops);
  } else {
    const at = quote === "" ? -1 : baseText.indexOf(quote);
    rangeOps = at === -1 ? undefined : planRangeOps(baseText, [{ start: at, end: at + quote.length, insert: quote }]);
  }
  return rangeOps?.flatMap((op) => (op.kind === "insertAtStart" ? [] : [{ search: op.search, nth: op.nth }]));
}

/**
 * The indexes into a paragraph's tracked `changes` (of any type) that `fingerprints` claim: for each, the first
 * change with its type and text that isn't in `used` or already claimed. `undefined` when one has no such change.
 */
export function claimChanges(
  changes: readonly { type: string; text: string }[],
  fingerprints: ChangeFingerprint[],
  used: ReadonlySet<number>,
): number[] | undefined {
  const claimed: number[] = [];
  for (const { type, text } of fingerprints) {
    const i = changes.findIndex((c, k) => c.type === type && c.text === text && !used.has(k) && !claimed.includes(k));
    if (i === -1) return undefined;
    claimed.push(i);
  }
  return claimed;
}

/**
 * The paragraph's text before `records` (all for one paragraph) were applied, when `live` is exactly what they
 * left, whatever order they were applied in. `undefined` once the lawyer has edited the paragraph since.
 */
export function textBeforeRecords(live: string, records: AppliedRecord[]): string | undefined {
  const left = [...records];
  let text = live;
  while (left.length > 0) {
    // A record that changed no text (a flag) is taken first, so it can't hide the edit that led to `text`.
    let i = left.findIndex((r) => r.postText === text && r.preText === text);
    if (i === -1) i = left.findIndex((r) => r.postText === text);
    const record = left[i];
    if (i === -1 || record === undefined) return undefined;
    left.splice(i, 1);
    text = record.preText;
  }
  return text;
}

/** Sorts each record's suggestion id into the report under its outcome (`outcomes[i]` for `records[i]`). */
export function toRejectReport(records: AppliedRecord[], outcomes: (keyof RejectReport)[]): RejectReport {
  const report: RejectReport = { restored: [], leftAlone: [], unverified: [] };
  records.forEach((record, i) => report[outcomes[i] ?? "leftAlone"].push(record.suggestionId));
  return report;
}
