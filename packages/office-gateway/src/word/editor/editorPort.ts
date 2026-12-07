import type { AppliedRecord, ChangeFingerprint, TextOp } from "@counsel/shared";
import { decideFlag, decideOps, type ApplyMode } from "./decide";
import { planRangeOps, type RangeOp } from "./rangePlan";

/**
 * A suggestion to write. `baseText` is the paragraph text Counsel read; an edit's `ops` apply to it. An
 * `insertParagraph` adds a paragraph reading `text` before or after its paragraph (the anchor); a `deleteParagraph`
 * deletes its paragraph. `comment` is inserted verbatim (the pane builds `Counsel: <rationale>`, then the source
 * quote on its own line when there is one). When `pid` is gone, the paragraph is found again by `baseText`, nearest
 * the suggestion's `ordinal`.
 */
export type ApplyTarget =
  | {
      kind: "edit";
      suggestionId: string;
      pid: string;
      baseText: string;
      ordinal?: number;
      ops: TextOp[];
      mode: ApplyMode;
      comment?: string;
    }
  | {
      kind: "flag";
      suggestionId: string;
      pid: string;
      baseText: string;
      ordinal?: number;
      quote: string;
      comment: string;
    }
  | {
      kind: "insertParagraph";
      suggestionId: string;
      pid: string;
      baseText: string;
      ordinal?: number;
      position: "before" | "after";
      text: string;
      comment?: string;
    }
  | {
      kind: "deleteParagraph";
      suggestionId: string;
      pid: string;
      baseText: string;
      ordinal?: number;
      comment?: string;
    };

/** A target that writes into its paragraph's text. */
export type TextTarget = Extract<ApplyTarget, { kind: "edit" | "flag" }>;
/** A target that inserts a paragraph next to its paragraph, or deletes its paragraph. */
export type ParagraphTarget = Extract<ApplyTarget, { kind: "insertParagraph" | "deleteParagraph" }>;

export function isParagraphTarget(target: ApplyTarget): target is ParagraphTarget {
  return target.kind === "insertParagraph" || target.kind === "deleteParagraph";
}

/**
 * Whether an inserted paragraph's text holds a line break: Word could split it into two paragraphs while the
 * record names one, so such a paragraph is never inserted (`not_placed`).
 */
export function holdsLineBreak(text: string): boolean {
  return /[\n\r\v\u2028\u2029]/.test(text);
}

/** The shared contract's types, so the service can save the records Reject this run needs. */
export type { AppliedRecord, ChangeFingerprint } from "@counsel/shared";

/**
 * A record for Reject this run, with its suggestion's `ordinal` (where Counsel read its paragraph): of several
 * paragraphs that read what its paragraph should once its id is gone, the one nearest it is found.
 */
export type RejectRecord = AppliedRecord & { ordinal?: number };

/**
 * `appliedOps` are the ops written (after rebase or re-anchor). `verified` is false when the text read back isn't
 * `applyOps(preText, appliedOps)`, a comment can't be confirmed, or the write failed partway and the record holds
 * only what landed. `record.pid` is the paragraph's id when written: not the target's when it was found by its text.
 */
export type ApplyResult =
  | { suggestionId: string; status: "applied"; verified: boolean; appliedOps: TextOp[]; record: AppliedRecord }
  | { suggestionId: string; status: "conflict" }
  | { suggestionId: string; status: "failed"; reason: "not_placed" | "office_error" }
  | { suggestionId: string; status: "blocked"; reason: "locked" | "read_only" };

/**
 * What Reject this run did, by suggestion id, in input order.
 * - `restored`: its changes were rejected and its comments deleted, and the paragraph reads as before (or the
 *   lawyer has edited it since, so there is nothing to compare).
 * - `unverified`: rejected, but the text read back isn't what it was before (the web doesn't always restore it,
 *   probe).
 * - `leftAlone`: nothing of it was touched, because its paragraph is gone (its id is gone and its text doesn't find
 *   it alone) or locked, or because one of its changes can't be told apart from someone else's: a change is gone, or
 *   the paragraph holds more or fewer changes with the same type and text than right after the apply or than this
 *   call's records claim. An inserted paragraph that holds a comment the lawyer added, or whose comment the lawyer
 *   replied to, is left alone too: rejecting it would remove the paragraph with every comment and reply on it.
 * - `commentsKept`: a comment the lawyer replied to was kept (deleting a comment deletes its replies): restored or
 *   unverified with that comment left in place, or an inserted paragraph left alone for it.
 */
export type RejectReport = { restored: string[]; leftAlone: string[]; unverified: string[]; commentsKept: string[] };

/**
 * A pending suggestion to highlight: the ranges of its `ops` on `baseText`, or its `quote` when it has no ops (a
 * flag, or a paragraph suggestion: in its anchor or in the paragraph to delete). When `pid` is gone, the paragraph is
 * found again by `baseText`, nearest `ordinal`.
 */
export type HighlightTarget = { pid: string; baseText: string; ordinal?: number; ops: TextOp[]; quote: string };

/** Writes suggestions into the document as tracked changes and comments, rejects them, and highlights targets. */
export interface WordEditorPort {
  /** One result per target, in input order. */
  apply(targets: ApplyTarget[]): Promise<ApplyResult[]>;
  /**
   * In each record's paragraph (by its id, or once that is gone by the text its records left, `wantForRecords`,
   * nearest its suggestion's ordinal), rejects the tracked changes matching its fingerprints and deletes its comments
   * that have no replies; a record whose changes can't be told apart from someone else's is left alone (see
   * `RejectReport`). Never touches other tracked changes (the
   * lawyer's or a co-author's) or the tracking mode. Rejects with a `CounselError` when Word fails before anything
   * was rejected, or when the write failed and Word can't be re-read to tell what landed.
   */
  rejectRun(records: RejectRecord[]): Promise<RejectReport>;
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
  target: TextTarget,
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

/** A tracked change's type and text as one key, as in `AppliedRecord.keyCounts`. */
export function fingerprintKey({ type, text }: { type: string; text: string }): string {
  return `${type}:${text}`;
}

/** For each key among `fingerprints`, how many of a paragraph's tracked `changes` have it. */
export function keyCountsOf(
  fingerprints: ChangeFingerprint[],
  changes: readonly { type: string; text: string }[],
): Record<string, number> {
  const counts = new Map(fingerprints.map((f) => [fingerprintKey(f), 0]));
  for (const change of changes) {
    const key = fingerprintKey(change);
    const n = counts.get(key);
    if (n !== undefined) counts.set(key, n + 1);
  }
  return Object.fromEntries(counts);
}

/**
 * The records (this call's for one paragraph, whose tracked changes are `changes`) Reject this run may touch. For
 * every key among a record's fingerprints, the paragraph must hold exactly as many changes with that key as right
 * after the record was applied, and as many as the records' fingerprints claim; otherwise one of them may be the
 * lawyer's, or Counsel's may have been accepted. A record that fails leaves its changes in place, so every record
 * sharing one of its keys is left alone too.
 */
export function unambiguousRecords(
  changes: readonly { type: string; text: string }[],
  records: AppliedRecord[],
): AppliedRecord[] {
  const current = new Map<string, number>();
  for (const change of changes) current.set(fingerprintKey(change), (current.get(fingerprintKey(change)) ?? 0) + 1);
  const claimed = new Map<string, number>();
  for (const f of records.flatMap((r) => r.fingerprints)) {
    claimed.set(fingerprintKey(f), (claimed.get(fingerprintKey(f)) ?? 0) + 1);
  }
  const keysOf = (record: AppliedRecord) => new Set(record.fingerprints.map(fingerprintKey));
  const blocked = new Set<string>();
  for (const record of records) {
    const clear = [...keysOf(record)].every((key) => {
      const n = current.get(key) ?? 0;
      return n === record.keyCounts[key] && n === claimed.get(key);
    });
    if (!clear) for (const key of keysOf(record)) blocked.add(key);
  }
  for (let grew = true; grew; ) {
    grew = false;
    for (const record of records) {
      const keys = [...keysOf(record)];
      if (keys.some((key) => blocked.has(key)) && keys.some((key) => !blocked.has(key))) {
        for (const key of keys) blocked.add(key);
        grew = true;
      }
    }
  }
  return records.filter((record) => [...keysOf(record)].every((key) => !blocked.has(key)));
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

/**
 * The text the paragraph read right after `records` (all for one paragraph) were applied, to find it again by when
 * its id is gone: the post-apply text from which `textBeforeRecords` undoes them all, unless none or several do.
 */
export function textAfterRecords(records: AppliedRecord[]): string | undefined {
  const ends = new Set(records.map((r) => r.postText).filter((text) => textBeforeRecords(text, records) !== undefined));
  return ends.size === 1 ? [...ends][0] : undefined;
}

/**
 * How to find again, once its id is gone, the paragraph `records` (all for one paragraph) were applied to: by the text
 * they left it reading (`textAfterRecords`); or, when one of them deleted it as a tracked change (so it reads `""`), by
 * the text it reads marked as deleted, which is what it read when it was deleted. Empty when neither can be told.
 */
export function wantForRecords(records: AppliedRecord[]): { text?: string; deletedText?: string } {
  const text = textAfterRecords(records);
  const deleted = records.find((r) => r.kind === "deleteParagraph");
  if (text === "" && deleted !== undefined) return { deletedText: deleted.preText };
  return text === undefined ? {} : { text };
}

/** The ordinal the first of `records` that has one carries, for a want. */
export function ordinalFor(records: RejectRecord[]): { ordinal?: number } {
  const ordinal = records.find((r) => r.ordinal !== undefined)?.ordinal;
  return ordinal === undefined ? {} : { ordinal };
}

export type RejectOutcome = "restored" | "unverified" | "leftAlone";

/**
 * Sorts each record's suggestion id into the report under its outcome (`outcomes[i]` for `records[i]`), and into
 * `commentsKept` when `kept[i]`.
 */
export function toRejectReport(
  records: RejectRecord[],
  outcomes: RejectOutcome[],
  kept: boolean[] = [],
): RejectReport {
  const report: RejectReport = { restored: [], leftAlone: [], unverified: [], commentsKept: [] };
  records.forEach((record, i) => {
    const outcome = outcomes[i] ?? "leftAlone";
    report[outcome].push(record.suggestionId);
    if (kept[i] === true) report.commentsKept.push(record.suggestionId);
  });
  return report;
}
