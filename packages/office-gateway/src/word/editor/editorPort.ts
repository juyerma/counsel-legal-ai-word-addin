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

/** Writes suggestions into the document as tracked changes and comments. */
export interface WordEditorPort {
  /** One result per target, in input order. */
  apply(targets: ApplyTarget[]): Promise<ApplyResult[]>;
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
