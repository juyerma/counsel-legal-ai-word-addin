import { applyOps, type TextOp } from "@counsel/shared";
import type { Capabilities } from "../../capabilities";
import { toCounselError } from "../../errors";
import type { WriteQueue } from "../../queue/writeQueue";
import { queueCanonicalText } from "../canonicalText";
import { locateParagraphs, queueIdentityCheck } from "../locate";
import { runWord, type RunWordDeps, type WordRunMetrics } from "../runWord";
import { escapeWordSearch } from "../searchEscape";
import {
  planTarget,
  type ApplyResult,
  type ApplyTarget,
  type ChangeFingerprint,
  type WordEditorPort,
} from "./editorPort";
import type { RangeOp } from "./rangePlan";

/** Targets per `Word.run`; each group is one WriteQueue job. */
export const APPLY_GROUP_SIZE = 5;

export type OfficeWordEditorDeps = {
  caps: Capabilities;
  queue: WriteQueue;
  /** Defaults to the global `Word.run`, looked up per call. */
  run?: typeof Word.run;
  onRun?: (m: WordRunMetrics) => void;
};

type Sync = () => Promise<void>;
type TrackingMode = Word.Document["changeTrackingMode"];

/** A range op and, unless it inserts at the paragraph start, the search that finds its range. */
type Step = { op: RangeOp; hits?: Word.RangeCollection };

/** A target that reached the write step. */
type Write = {
  /** Its position in the group. */
  index: number;
  target: ApplyTarget;
  paragraph: Word.Paragraph;
  preText: string;
  /** The paragraph's tracked changes before writing. */
  before: ChangeFingerprint[];
  /** The ids of the paragraph's comments before writing, read only for a target with a comment. */
  commentsBefore?: string[];
  ops: TextOp[];
  steps: Step[];
  comment?: Word.Comment;
  commentId?: string;
};

type GroupState = { results: (ApplyResult | undefined)[]; userMode?: TrackingMode; writes?: Write[] };

const NBSP = "\u00a0";
/** Codes Word reports for a write to a document the user can't edit. */
const READ_ONLY_CODES = new Set(["AccessDenied", "InvalidOperation"]);

export function createOfficeWordEditor(deps: OfficeWordEditorDeps): WordEditorPort {
  const runDeps: RunWordDeps = { run: deps.run, onRun: deps.onRun };
  return {
    async apply(targets) {
      const results = await Promise.all(
        groupTargets(targets).map((group) =>
          deps.queue.write({ label: "apply", priority: "user", run: () => applyGroup(group, deps.caps, runDeps) }),
        ),
      );
      return results.flat();
    },
  };
}

/**
 * Consecutive targets, at most `APPLY_GROUP_SIZE` per group and one per paragraph, so a later suggestion for a
 * paragraph is decided against the text the earlier one wrote.
 */
function groupTargets(targets: ApplyTarget[]): ApplyTarget[][] {
  const groups: ApplyTarget[][] = [];
  let group: ApplyTarget[] = [];
  for (const target of targets) {
    if (group.length === APPLY_GROUP_SIZE || group.some((t) => t.pid === target.pid)) {
      groups.push(group);
      group = [];
    }
    group.push(target);
  }
  if (group.length > 0) groups.push(group);
  return groups;
}

/** Applies one group in one `Word.run`; if a sync fails once writing has started, re-reads what landed. */
async function applyGroup(group: ApplyTarget[], caps: Capabilities, runDeps: RunWordDeps): Promise<ApplyResult[]> {
  const state: GroupState = { results: group.map(() => undefined) };
  try {
    await runWord("apply", (ctx, sync) => applyBatch(ctx, sync, group, caps, state), runDeps);
  } catch (e) {
    if (state.writes !== undefined) {
      const { writes, userMode } = state;
      const recovered = await recover(writes, userMode, toCounselError(e).officeCode, caps, runDeps);
      writes.forEach((w, k) => {
        state.results[w.index] = recovered[k];
      });
    }
  }
  // Targets still undecided failed before anything was written.
  return group.map((target, i) => state.results[i] ?? failed(target, "office_error"));
}

async function applyBatch(
  ctx: Word.RequestContext,
  sync: Sync,
  group: ApplyTarget[],
  caps: Capabilities,
  state: GroupState,
): Promise<void> {
  // 1. Locate the paragraphs and read their text, lock, tracked changes and comments, and the user's tracking mode.
  const found = await locateParagraphs(ctx, sync, new Set(group.map((t) => t.pid)), "uniqueLocalId");
  const doc = ctx.document;
  doc.load("changeTrackingMode");
  const reads = group.map((target) => {
    const located = found.get(target.pid);
    if (!located) return undefined;
    const { paragraph } = located;
    return {
      paragraph,
      check: queueIdentityCheck(located),
      text: queueCanonicalText(paragraph, caps),
      control: paragraph.parentContentControlOrNullObject.load("cannotEdit"),
      changes: paragraph.getTrackedChanges().load("type,text"),
      comments: target.comment === undefined ? undefined : paragraph.getComments().load("id"),
    };
  });
  await sync();
  const userMode = doc.changeTrackingMode;
  state.userMode = userMode;

  // 2. Decide each target and search for its ranges.
  const writes: Write[] = [];
  group.forEach((target, index) => {
    const read = reads[index];
    if (!read) {
      state.results[index] = { suggestionId: target.suggestionId, status: "conflict" };
      return;
    }
    read.check();
    if (!read.control.isNullObject && read.control.cannotEdit) {
      state.results[index] = { suggestionId: target.suggestionId, status: "blocked", reason: "locked" };
      return;
    }
    const preText = read.text();
    const plan = planTarget(target, preText);
    if (plan.kind === "conflict") {
      state.results[index] = { suggestionId: target.suggestionId, status: "conflict" };
      return;
    }
    if (plan.kind === "not_placed") {
      state.results[index] = failed(target, "not_placed");
      return;
    }
    const steps = plan.rangeOps.map((op): Step => {
      if (op.kind === "insertAtStart") return { op };
      const hits = read.paragraph.search(escapeWordSearch(op.search), { matchCase: true });
      return { op, hits: hits.load({ select: "text", top: op.nth + 1 }) };
    });
    writes.push({
      index,
      target,
      paragraph: read.paragraph,
      preText,
      before: fingerprintsOf(read.changes),
      ...(read.comments ? { commentsBefore: read.comments.items.map((c) => c.id) } : {}),
      ops: plan.ops,
      steps,
    });
  });
  if (writes.some((w) => w.steps.some((step) => step.hits !== undefined))) await sync();
  const placed = writes.filter((w) => {
    if (w.steps.every(reached)) return true;
    state.results[w.index] = failed(w.target, "not_placed");
    return false;
  });
  if (placed.length === 0) return;

  // 3. Write as tracked changes, then restore the user's mode in the same batch.
  doc.changeTrackingMode = "TrackAll";
  for (const w of placed) w.comment = queueWrites(w);
  doc.changeTrackingMode = userMode;
  for (const w of placed) w.comment?.load("id");
  state.writes = placed;
  await sync();
  for (const w of placed) w.commentId = w.comment?.id;

  // 4. Read back to verify and fingerprint.
  const after = placed.map((w) => ({
    text: queueCanonicalText(w.paragraph, caps),
    changes: w.paragraph.getTrackedChanges().load("type,text"),
  }));
  await sync();
  placed.forEach((w, k) => {
    const read = after[k];
    if (!read) return;
    const postText = read.text();
    const commentIds = w.commentId === undefined ? [] : [w.commentId];
    const commentConfirmed = w.target.comment === undefined || w.commentId !== undefined;
    const verified = commentConfirmed && postText === applyOps(w.preText, w.ops);
    const fingerprints = newChanges(w.before, fingerprintsOf(read.changes));
    state.results[w.index] = appliedResult(w, verified, postText, fingerprints, commentIds);
  });
}

/**
 * Word found the planned occurrence, and every match up to it is the searched text, so Word counted matches the
 * way the plan did.
 */
function reached({ op, hits }: Step): boolean {
  if (op.kind === "insertAtStart") return true;
  const items = hits?.items ?? [];
  const same = (text: string) => text.replaceAll(NBSP, " ") === op.search.replaceAll(NBSP, " ");
  return items.length > op.nth && items.slice(0, op.nth + 1).every((hit) => same(hit.text));
}

function hitOf({ op, hits }: Step): Word.Range | undefined {
  return op.kind === "insertAtStart" ? undefined : hits?.items[op.nth];
}

/**
 * Queues a target's writes from last to first, then its comment: on the first inserted text, on the paragraph when
 * the edit only deletes, or on the quote for a flag.
 */
function queueWrites(w: Write): Word.Comment | undefined {
  let anchor: Word.Range | undefined;
  if (w.target.kind === "flag") {
    anchor = w.steps[0] && hitOf(w.steps[0]);
  } else {
    for (const step of [...w.steps].reverse()) anchor = writeStep(w.paragraph, step) ?? anchor;
  }
  const { comment } = w.target;
  return comment === undefined ? undefined : (anchor ?? w.paragraph.getRange("Whole")).insertComment(comment);
}

/** Returns the inserted range, if any. */
function writeStep(paragraph: Word.Paragraph, step: Step): Word.Range | undefined {
  const { op } = step;
  if (op.kind === "insertAtStart") {
    return op.insert === "" ? undefined : paragraph.getRange("Start").insertText(op.insert, "Before");
  }
  const hit = hitOf(step);
  if (!hit) throw new Error("apply: writing a range that wasn't placed");
  if (op.kind === "insertAfter") return op.insert === "" ? undefined : hit.insertText(op.insert, "After");
  if (op.insert === op.search) return undefined;
  if (op.insert !== "") return hit.insertText(op.insert, "Replace");
  hit.delete();
  return undefined;
}

/**
 * After a failed sync, re-reads the group's written paragraphs in a fresh batch. Its first command restores the
 * user's tracking mode, which the failed batch may not have reached, so the mode comes back even if the re-read
 * fails. A target with new tracked changes or new comments since its read is applied, unverified, and recorded so
 * Reject this run can find what landed. The others failed, or are blocked when Word refused the writes.
 */
async function recover(
  writes: Write[],
  userMode: TrackingMode | undefined,
  code: string | undefined,
  caps: Capabilities,
  runDeps: RunWordDeps,
): Promise<ApplyResult[]> {
  const failure = (w: Write): ApplyResult =>
    code !== undefined && READ_ONLY_CODES.has(code)
      ? { suggestionId: w.target.suggestionId, status: "blocked", reason: "read_only" }
      : failed(w.target, "office_error");
  try {
    return await runWord(
      "apply_recover",
      async (ctx, sync) => {
        if (userMode !== undefined) ctx.document.changeTrackingMode = userMode;
        const found = await locateParagraphs(ctx, sync, new Set(writes.map((w) => w.target.pid)), "uniqueLocalId");
        const reads = writes.map((w) => {
          const located = found.get(w.target.pid);
          if (!located) return undefined;
          const { paragraph } = located;
          return {
            check: queueIdentityCheck(located),
            text: queueCanonicalText(paragraph, caps),
            changes: paragraph.getTrackedChanges().load("type,text"),
            comments: w.commentsBefore === undefined ? undefined : paragraph.getComments().load("id"),
          };
        });
        await sync();
        return writes.map((w, k): ApplyResult => {
          const read = reads[k];
          if (!read) return failure(w);
          read.check();
          const fingerprints = w.target.kind === "flag" ? [] : newChanges(w.before, fingerprintsOf(read.changes));
          const before = new Set(w.commentsBefore);
          const commentIds = (read.comments?.items ?? []).map((c) => c.id).filter((id) => !before.has(id));
          if (fingerprints.length === 0 && commentIds.length === 0) return failure(w);
          return appliedResult(w, false, read.text(), fingerprints, commentIds);
        });
      },
      runDeps,
    );
  } catch {
    return writes.map(failure);
  }
}

function appliedResult(
  w: Write,
  verified: boolean,
  postText: string,
  fingerprints: ChangeFingerprint[],
  commentIds: string[],
): ApplyResult {
  const { target, preText, ops } = w;
  return {
    suggestionId: target.suggestionId,
    status: "applied",
    verified,
    appliedOps: ops,
    record: {
      suggestionId: target.suggestionId,
      pid: target.pid,
      fingerprints: target.kind === "flag" ? [] : fingerprints,
      commentIds,
      preText,
      postText,
    },
  };
}

function failed(target: ApplyTarget, reason: "not_placed" | "office_error"): ApplyResult {
  return { suggestionId: target.suggestionId, status: "failed", reason };
}

function fingerprintsOf(changes: Word.TrackedChangeCollection): ChangeFingerprint[] {
  return changes.items.flatMap((change): ChangeFingerprint[] => {
    const type = String(change.type);
    return type === "Added" || type === "Deleted" ? [{ type, text: change.text }] : [];
  });
}

/** The changes in `after` beyond those in `before`, counted as a multiset. */
function newChanges(before: ChangeFingerprint[], after: ChangeFingerprint[]): ChangeFingerprint[] {
  const unmatched = [...before];
  return after.filter((change) => {
    const i = unmatched.findIndex((b) => b.type === change.type && b.text === change.text);
    if (i === -1) return true;
    unmatched.splice(i, 1);
    return false;
  });
}
