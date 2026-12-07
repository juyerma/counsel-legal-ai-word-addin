import { applyOps, type TextOp } from "@counsel/shared";
import type { Capabilities } from "../../capabilities";
import { toCounselError } from "../../errors";
import type { WriteQueue } from "../../queue/writeQueue";
import { queueCanonicalText } from "../canonicalText";
import { locateParagraphs, locateParagraphsOrText, queueIdentityCheck, type LocatedParagraph } from "../locate";
import { runWord, type RunWordDeps, type WordRunMetrics } from "../runWord";
import { escapeWordSearch } from "../searchEscape";
import {
  claimChanges,
  fingerprintKey,
  holdsLineBreak,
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
  type ApplyTarget,
  type ChangeFingerprint,
  type HighlightTarget,
  type ParagraphTarget,
  type RejectOutcome,
  type RejectReport,
  type SearchRange,
  type TextTarget,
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
/** A tracked change as Word reports it, of any type. */
type Change = { type: string; text: string };

/** A range op and, unless it inserts at the paragraph start, the search that finds its range. */
type Step = { op: RangeOp; hits?: Word.RangeCollection };

/** A target that reached the write step. */
type Write = {
  /** Its position in the group. */
  index: number;
  target: TextTarget;
  paragraph: Word.Paragraph;
  /** The paragraph's id now: the target's, or the one it was found again under by its text. */
  pid: string;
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

/** What the groups of one `apply` call share. */
type ApplyCall = {
  targets: ApplyTarget[];
  /**
   * Each target pid's paragraph id (its own, or the one it was found again under by its text), set by the first
   * group to locate the call. A pid it lacks is a conflict: not found, or not told apart from another paragraph.
   */
  resolved?: Map<string, string>;
};

const NBSP = "\u00a0";
/** Codes Word reports for a write to a document the user can't edit. */
const READ_ONLY_CODES = new Set(["AccessDenied", "InvalidOperation"]);

export function createOfficeWordEditor(deps: OfficeWordEditorDeps): WordEditorPort {
  const { caps, queue } = deps;
  const runDeps: RunWordDeps = { run: deps.run, onRun: deps.onRun };
  // Temporary highlights aren't document content, so they take the read lane.
  const read = (label: string, fn: (ctx: Word.RequestContext, sync: Sync) => Promise<void>) =>
    queue.read(label, () => runWord(label, fn, runDeps));
  return {
    async apply(targets) {
      const call: ApplyCall = { targets };
      const groups = groupTargets(targets);
      const results = await Promise.all(
        groups.map((group) =>
          queue.write({
            label: "apply",
            priority: "user",
            run: async () =>
              "paragraph" in group
                ? [await applyParagraph(group.paragraph, call, caps, runDeps)]
                : applyGroup(group.text, call, caps, runDeps),
          }),
        ),
      );
      const byIndex = new Map(
        groups.flatMap((group, g) => group.indexes.map((index, k) => [index, results[g]?.[k]] as const)),
      );
      return targets.flatMap((_, index) => byIndex.get(index) ?? []);
    },

    async rejectRun(records) {
      if (records.length === 0) return toRejectReport([], []);
      return queue.write({ label: "reject", priority: "user", run: () => rejectRecords(records, caps, runDeps) });
    },

    async highlight(targets) {
      if (!caps.word?.highlight || targets.length === 0) return;
      await read("highlight", (ctx, sync) => highlightBatch(ctx, sync, targets, caps));
    },

    async clearHighlights(targets) {
      if (!caps.word?.highlight) return;
      await read("clear_highlights", (ctx, sync) => clearBatch(ctx, sync, targets, caps));
    },
  };
}

/** The targets one `Word.run` applies, with their positions in the call: text targets, or one paragraph target. */
type Group = { indexes: number[]; text: TextTarget[] } | { indexes: number[]; paragraph: ParagraphTarget };

/**
 * Consecutive text targets, at most `APPLY_GROUP_SIZE` per group and one per paragraph, so a later suggestion for a
 * paragraph is decided against the text the earlier one wrote. Then each paragraph target alone, in input order.
 */
function groupTargets(targets: ApplyTarget[]): Group[] {
  const groups: Group[] = [];
  const paragraphs: Group[] = [];
  let group = { indexes: [] as number[], text: [] as TextTarget[] };
  targets.forEach((target, index) => {
    if (isParagraphTarget(target)) {
      paragraphs.push({ indexes: [index], paragraph: target });
      return;
    }
    if (group.text.length === APPLY_GROUP_SIZE || group.text.some((t) => t.pid === target.pid)) {
      groups.push(group);
      group = { indexes: [], text: [] };
    }
    group.indexes.push(index);
    group.text.push(target);
  });
  if (group.text.length > 0) groups.push(group);
  return [...groups, ...paragraphs];
}

/** Applies one group in one `Word.run`; if a sync fails once writing has started, re-reads what landed. */
async function applyGroup(
  group: TextTarget[],
  call: ApplyCall,
  caps: Capabilities,
  runDeps: RunWordDeps,
): Promise<ApplyResult[]> {
  const state: GroupState = { results: group.map(() => undefined) };
  try {
    await runWord("apply", (ctx, sync) => applyBatch(ctx, sync, group, call, caps, state), runDeps);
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
  group: TextTarget[],
  call: ApplyCall,
  caps: Capabilities,
  state: GroupState,
): Promise<void> {
  // 1. Locate the paragraphs and read their text, lock, tracked changes and comments, and the user's tracking mode.
  // A paragraph not found, or not told apart from another, is a conflict.
  const found = await locateGroup(ctx, sync, group, call, caps);
  const doc = ctx.document;
  doc.load("changeTrackingMode");
  // A group writes each paragraph once (`groupTargets`); a second target reaching one is a conflict.
  const claimed = new Set<string>();
  const reads = group.map((target) => {
    const located = found.get(target.pid);
    if (located === undefined) return undefined;
    const { paragraph } = located;
    const pid = paragraph.uniqueLocalId;
    if (claimed.has(pid)) return undefined;
    claimed.add(pid);
    return {
      paragraph,
      pid,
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
    const steps = plan.rangeOps.map(
      (op): Step => (op.kind === "insertAtStart" ? { op } : { op, hits: queueSearch(read.paragraph, op) }),
    );
    writes.push({
      index,
      target,
      paragraph: read.paragraph,
      pid: read.pid,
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
    const changes = fingerprintsOf(read.changes);
    const fingerprints = newChanges(w.before, changes);
    state.results[w.index] = appliedResult(w, verified, postText, { fingerprints, commentIds, changes });
  });
}

/**
 * The group's paragraphs, by target pid. The first group to run locates every target of the call, by id or else by
 * its text (`locateParagraphsOrText`), once and before any of the call's writes, and records each pid's paragraph
 * id; later groups find those ids only. A target absent from the result is a conflict.
 */
async function locateGroup(
  ctx: Word.RequestContext,
  sync: Sync,
  group: ApplyTarget[],
  call: ApplyCall,
  caps: Capabilities,
): Promise<Map<string, LocatedParagraph>> {
  if (call.resolved === undefined) {
    const wants = call.targets.map(({ pid, baseText, ordinal }) => ({ pid, text: baseText, ordinal }));
    const found = await locateParagraphsOrText(ctx, sync, caps, wants, "uniqueLocalId");
    const located = new Map([...found].flatMap(([pid, l]) => (l === "ambiguous" ? [] : [[pid, l] as const])));
    call.resolved = new Map([...located].map(([pid, l]) => [pid, l.paragraph.uniqueLocalId]));
    return located;
  }
  const { resolved } = call;
  const ids = new Set(group.flatMap((t) => resolved.get(t.pid) ?? []));
  const byId = await locateParagraphs(ctx, sync, ids, "uniqueLocalId");
  return new Map(
    group.flatMap((t) => {
      const id = resolved.get(t.pid);
      const located = id === undefined ? undefined : byId.get(id);
      return located ? [[t.pid, located] as const] : [];
    }),
  );
}

/** Searches the paragraph for a planned range, loading Word's matches up to it. */
function queueSearch(paragraph: Word.Paragraph, { search, nth }: SearchRange): Word.RangeCollection {
  return paragraph.search(escapeWordSearch(search), { matchCase: true }).load({ select: "text", top: nth + 1 });
}

/**
 * The planned range, when Word found it and every match up to it is the searched text, so Word counted matches the
 * way the plan did.
 */
function placedHit({ search, nth }: SearchRange, hits: Word.RangeCollection): Word.Range | undefined {
  const items = hits.items;
  const same = (text: string) => text.replaceAll(NBSP, " ") === search.replaceAll(NBSP, " ");
  return items.length > nth && items.slice(0, nth + 1).every((hit) => same(hit.text)) ? items[nth] : undefined;
}

function reached({ op, hits }: Step): boolean {
  return op.kind === "insertAtStart" || (hits !== undefined && placedHit(op, hits) !== undefined);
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
  const failure = (w: Write) => writeFailure(w.target, code);
  try {
    return await runWord(
      "apply_recover",
      async (ctx, sync) => {
        if (userMode !== undefined) ctx.document.changeTrackingMode = userMode;
        const found = await locateParagraphs(ctx, sync, new Set(writes.map((w) => w.pid)), "uniqueLocalId");
        const reads = writes.map((w) => {
          const located = found.get(w.pid);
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
          const changes = fingerprintsOf(read.changes);
          const fingerprints = w.target.kind === "flag" ? [] : newChanges(w.before, changes);
          const before = new Set(w.commentsBefore);
          const commentIds = (read.comments?.items ?? []).map((c) => c.id).filter((id) => !before.has(id));
          if (fingerprints.length === 0 && commentIds.length === 0) return failure(w);
          return appliedResult(w, false, read.text(), { fingerprints, commentIds, changes });
        });
      },
      runDeps,
    );
  } catch {
    return writes.map(failure);
  }
}

/** `changes`: the paragraph's tracked changes read back after writing, for the record's `keyCounts`. */
function appliedResult(
  w: Write,
  verified: boolean,
  postText: string,
  landed: { fingerprints: ChangeFingerprint[]; commentIds: string[]; changes: ChangeFingerprint[] },
): ApplyResult {
  const { target, pid, preText, ops } = w;
  const fingerprints = target.kind === "flag" ? [] : landed.fingerprints;
  return {
    suggestionId: target.suggestionId,
    status: "applied",
    verified,
    appliedOps: ops,
    record: {
      kind: "text",
      suggestionId: target.suggestionId,
      pid,
      fingerprints,
      commentIds: landed.commentIds,
      preText,
      postText,
      keyCounts: keyCountsOf(fingerprints, landed.changes),
    },
  };
}

function failed(target: ApplyTarget, reason: "not_placed" | "office_error"): ApplyResult {
  return { suggestionId: target.suggestionId, status: "failed", reason };
}

/** A target whose write sync failed and didn't land: blocked when Word refused it as read-only, else failed. */
function writeFailure(target: ApplyTarget, code: string | undefined): ApplyResult {
  return code !== undefined && READ_ONLY_CODES.has(code)
    ? { suggestionId: target.suggestionId, status: "blocked", reason: "read_only" }
    : failed(target, "office_error");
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

type InsertTarget = Extract<ParagraphTarget, { kind: "insertParagraph" }>;
type DeleteTarget = Extract<ParagraphTarget, { kind: "deleteParagraph" }>;

/** A paragraph target that reached its write sync. */
type ParagraphWrite = {
  target: ParagraphTarget;
  /** The id now of its paragraph: the anchor of an insert, or the paragraph to delete. */
  pid: string;
  /** The paragraph to delete's tracked changes before writing (none for an insert). */
  before: ChangeFingerprint[];
  /** The ids of the paragraph to delete's comments before writing, read only for a target with a comment. */
  commentsBefore?: string[];
};

type ParagraphState = { result?: ApplyResult; userMode?: TrackingMode; write?: ParagraphWrite };

/** Applies a paragraph target in its own `Word.run`; if a sync fails once writing has started, re-reads what landed. */
async function applyParagraph(
  target: ParagraphTarget,
  call: ApplyCall,
  caps: Capabilities,
  runDeps: RunWordDeps,
): Promise<ApplyResult> {
  if (target.kind === "insertParagraph" && holdsLineBreak(target.text)) return failed(target, "not_placed");
  const state: ParagraphState = {};
  try {
    await runWord(
      "apply",
      (ctx, sync) =>
        target.kind === "insertParagraph"
          ? insertBatch(ctx, sync, target, call, caps, state)
          : deleteBatch(ctx, sync, target, call, caps, state),
      runDeps,
    );
  } catch (e) {
    const { write, userMode } = state;
    if (write !== undefined) {
      state.result = await recoverParagraph(write, userMode, toCounselError(e).officeCode, caps, runDeps);
    }
  }
  return state.result ?? failed(target, "office_error");
}

function isLocked(control: Word.ContentControl): boolean {
  return !control.isNullObject && control.cannotEdit;
}

/**
 * Inserts a tracked paragraph next to the anchor: "after" it as the paragraph before the next one, because on Mac
 * `insertParagraph(…, "After")` hands the anchor's id to the new paragraph (probe). It takes the anchor's style
 * and list. Not placed after the last paragraph or next to a table; a conflict when the anchor's text changed or
 * the neighbour on that side already reads the text (an earlier apply landed).
 */
async function insertBatch(
  ctx: Word.RequestContext,
  sync: Sync,
  target: InsertTarget,
  call: ApplyCall,
  caps: Capabilities,
  state: ParagraphState,
): Promise<void> {
  const { suggestionId } = target;
  // 1. Locate the anchor; read its text, style, list, table and lock, its neighbour on the insert side, and the
  // user's tracking mode.
  const located = (await locateGroup(ctx, sync, [target], call, caps)).get(target.pid);
  if (located === undefined) {
    state.result = { suggestionId, status: "conflict" };
    return;
  }
  const anchor = located.paragraph;
  const pid = anchor.uniqueLocalId;
  const doc = ctx.document;
  doc.load("changeTrackingMode");
  const check = queueIdentityCheck(located);
  const anchorText = queueCanonicalText(anchor, caps);
  anchor.load("style,styleBuiltIn,isListItem,tableNestingLevel");
  const list = anchor.listOrNullObject.load("id");
  const listItem = anchor.listItemOrNullObject.load("level");
  const control = anchor.parentContentControlOrNullObject.load("cannotEdit");
  const after = target.position === "after";
  const neighbour = after ? anchor.getNextOrNullObject() : anchor.getPreviousOrNullObject();
  neighbour.load("tableNestingLevel,isListItem");
  await sync();
  check();
  const userMode = doc.changeTrackingMode;
  state.userMode = userMode;
  if (anchorText() !== target.baseText) {
    state.result = { suggestionId, status: "conflict" };
    return;
  }
  if (isLocked(control)) {
    state.result = { suggestionId, status: "blocked", reason: "locked" };
    return;
  }
  const inTable = anchor.tableNestingLevel > 0 || (!neighbour.isNullObject && neighbour.tableNestingLevel > 0);
  if ((after && neighbour.isNullObject) || inTable) {
    state.result = failed(target, "not_placed");
    return;
  }

  // 2. Read the neighbour's text, and its lock when the new paragraph goes at its start. Only once it is known to
  // exist: a method called on a null object may fail the sync.
  if (!neighbour.isNullObject) {
    const neighbourText = queueCanonicalText(neighbour, caps);
    const next = after ? neighbour.parentContentControlOrNullObject.load("cannotEdit") : undefined;
    await sync();
    if (next !== undefined && isLocked(next)) {
      state.result = { suggestionId, status: "blocked", reason: "locked" };
      return;
    }
    if (neighbourText() === target.text) {
      state.result = { suggestionId, status: "conflict" };
      return;
    }
  }

  // 3. Insert as a tracked change, restore the user's mode in the same batch, then comment on the new paragraph.
  doc.changeTrackingMode = "TrackAll";
  const created = (after ? neighbour : anchor).insertParagraph(target.text, "Before");
  if (anchor.styleBuiltIn === "Other") created.style = anchor.style;
  else created.styleBuiltIn = anchor.styleBuiltIn;
  // It may take on the list of the paragraph it went before, and attachToList fails on a list item.
  const neighbourInList = !neighbour.isNullObject && neighbour.isListItem;
  if (neighbourInList || (!after && anchor.isListItem)) created.detachFromList();
  if (anchor.isListItem) created.attachToList(list.id, listItem.level);
  doc.changeTrackingMode = userMode;
  const comment =
    target.comment === undefined ? undefined : created.getRange("Whole").insertComment(target.comment).load("id");
  created.load("uniqueLocalId");
  state.write = { target, pid, before: [] };
  await sync();
  const commentId = comment?.id;

  // 4. Read back the new paragraph and the anchor.
  const text = queueCanonicalText(created, caps);
  const changes = created.getTrackedChanges().load("type,text");
  const anchorAfter = queueCanonicalText(anchor, caps);
  await sync();
  // The paragraph is new: every tracked change in it is Counsel's.
  const landed = fingerprintsOf(changes);
  const verified =
    text() === target.text &&
    anchorAfter() === target.baseText &&
    (target.comment === undefined || commentId !== undefined);
  const commentIds = commentId === undefined ? [] : [commentId];
  state.result = paragraphApplied(target, verified, created.uniqueLocalId, {
    fingerprints: landed,
    commentIds,
    changes: landed,
  });
}

/**
 * Deletes a paragraph as a tracked change: it stays in the document, its text marked as deleted, so it reads `""`.
 * A conflict when its text changed; not placed in a table.
 */
async function deleteBatch(
  ctx: Word.RequestContext,
  sync: Sync,
  target: DeleteTarget,
  call: ApplyCall,
  caps: Capabilities,
  state: ParagraphState,
): Promise<void> {
  const { suggestionId } = target;
  // 1. Locate the paragraph; read its text, table, lock, tracked changes and comments, and the user's mode.
  const located = (await locateGroup(ctx, sync, [target], call, caps)).get(target.pid);
  if (located === undefined) {
    state.result = { suggestionId, status: "conflict" };
    return;
  }
  const { paragraph } = located;
  const pid = paragraph.uniqueLocalId;
  const doc = ctx.document;
  doc.load("changeTrackingMode");
  const check = queueIdentityCheck(located);
  const text = queueCanonicalText(paragraph, caps);
  paragraph.load("tableNestingLevel");
  const control = paragraph.parentContentControlOrNullObject.load("cannotEdit");
  const changes = paragraph.getTrackedChanges().load("type,text");
  const comments = target.comment === undefined ? undefined : paragraph.getComments().load("id");
  await sync();
  check();
  const userMode = doc.changeTrackingMode;
  state.userMode = userMode;
  if (text() !== target.baseText) {
    state.result = { suggestionId, status: "conflict" };
    return;
  }
  if (isLocked(control)) {
    state.result = { suggestionId, status: "blocked", reason: "locked" };
    return;
  }
  if (paragraph.tableNestingLevel > 0) {
    state.result = failed(target, "not_placed");
    return;
  }

  // 2. Comment on the paragraph, then delete it as a tracked change; restore the user's mode in the same batch.
  doc.changeTrackingMode = "TrackAll";
  const comment =
    target.comment === undefined ? undefined : paragraph.getRange("Whole").insertComment(target.comment).load("id");
  paragraph.delete();
  doc.changeTrackingMode = userMode;
  const before = fingerprintsOf(changes);
  state.write = { target, pid, before, ...(comments ? { commentsBefore: comments.items.map((c) => c.id) } : {}) };
  await sync();
  const commentId = comment?.id;

  // 3. Read the same paragraph back.
  const textAfter = queueCanonicalText(paragraph, caps);
  const changesAfter = paragraph.getTrackedChanges().load("type,text");
  await sync();
  const landed = fingerprintsOf(changesAfter);
  const verified = textAfter() === "" && (target.comment === undefined || commentId !== undefined);
  const commentIds = commentId === undefined ? [] : [commentId];
  state.result = paragraphApplied(target, verified, pid, {
    fingerprints: newChanges(before, landed),
    commentIds,
    changes: landed,
  });
}

/**
 * After a failed sync, re-reads a paragraph target in a fresh batch whose first command restores the user's mode.
 * An insert landed when the anchor's neighbour on its side reads the text (it didn't before writing); a delete
 * landed when its paragraph reads `""`. Either is applied, unverified; otherwise it failed (or is blocked when Word
 * refused the writes).
 */
async function recoverParagraph(
  w: ParagraphWrite,
  userMode: TrackingMode | undefined,
  code: string | undefined,
  caps: Capabilities,
  runDeps: RunWordDeps,
): Promise<ApplyResult> {
  const { target } = w;
  const failure = writeFailure(target, code);
  try {
    return await runWord(
      "apply_recover",
      async (ctx, sync) => {
        if (userMode !== undefined) ctx.document.changeTrackingMode = userMode;
        const located = (await locateParagraphs(ctx, sync, new Set([w.pid]), "uniqueLocalId")).get(w.pid);
        if (!located) return failure;
        const check = queueIdentityCheck(located);
        let paragraph = located.paragraph;
        if (target.kind === "insertParagraph") {
          const side =
            target.position === "after" ? paragraph.getNextOrNullObject() : paragraph.getPreviousOrNullObject();
          side.load("uniqueLocalId");
          await sync();
          check();
          if (side.isNullObject) return failure;
          paragraph = side;
        }
        const text = queueCanonicalText(paragraph, caps);
        const changes = paragraph.getTrackedChanges().load("type,text");
        const comments = target.comment === undefined ? undefined : paragraph.getComments().load("id");
        await sync();
        check();
        const landed = fingerprintsOf(changes);
        const before = new Set(w.commentsBefore);
        const commentIds = (comments?.items ?? []).map((c) => c.id).filter((id) => !before.has(id));
        if (target.kind === "insertParagraph") {
          if (text() !== target.text) return failure;
          return paragraphApplied(target, false, paragraph.uniqueLocalId, {
            fingerprints: landed,
            commentIds,
            changes: landed,
          });
        }
        if (text() !== "") return failure;
        return paragraphApplied(target, false, w.pid, {
          fingerprints: newChanges(w.before, landed),
          commentIds,
          changes: landed,
        });
      },
      runDeps,
    );
  } catch {
    return failure;
  }
}

/**
 * A paragraph target's result: an insert's record names the new paragraph and reads `""` before; a delete's reads
 * `""` after. `changes`: the paragraph's tracked changes read back after writing, for the record's `keyCounts`.
 */
function paragraphApplied(
  target: ParagraphTarget,
  verified: boolean,
  pid: string,
  landed: { fingerprints: ChangeFingerprint[]; commentIds: string[]; changes: ChangeFingerprint[] },
): ApplyResult {
  const { suggestionId } = target;
  const inserted = target.kind === "insertParagraph";
  return {
    suggestionId,
    status: "applied",
    verified,
    appliedOps: [],
    record: {
      kind: target.kind,
      suggestionId,
      pid,
      fingerprints: landed.fingerprints,
      commentIds: landed.commentIds,
      preText: inserted ? "" : target.baseText,
      postText: inserted ? target.text : "",
      keyCounts: keyCountsOf(landed.fingerprints, landed.changes),
    },
  };
}

/** Every tracked change in the collection, of any type, so indexes match `items`. */
function changesOf(changes: Word.TrackedChangeCollection): Change[] {
  return changes.items.map((change) => ({ type: String(change.type), text: change.text }));
}

/** A record whose rejects and comment deletes were queued. */
type QueuedReject = {
  /** Its position in the records. */
  index: number;
  record: AppliedRecord;
  /** Its paragraph's id now: the record's, or the one it was found again under by its text. */
  pid: string;
  changes: Word.TrackedChange[];
  /** Its comments still in the paragraph that nobody replied to. */
  comments: Word.Comment[];
  commentIds: string[];
};

type RejectState = {
  outcomes: RejectOutcome[];
  /** Per record: a comment of it was kept because the lawyer replied to it. */
  kept: boolean[];
  /** Each paragraph's canonical text and tracked changes before rejecting. */
  before: Map<string, { text: string; changes: Change[] }>;
  /** The records whose writes were queued, in queue order; set once the write sync is queued. */
  queued?: QueuedReject[];
};

/** Rejects in one `Word.run`; if the write sync fails, re-reads what landed. */
async function rejectRecords(
  records: AppliedRecord[],
  caps: Capabilities,
  runDeps: RunWordDeps,
): Promise<RejectReport> {
  const state: RejectState = { outcomes: records.map(() => "leftAlone"), kept: [], before: new Map() };
  try {
    await runWord("reject", (ctx, sync) => rejectBatch(ctx, sync, records, caps, state), runDeps);
  } catch (e) {
    const { queued } = state;
    if (queued === undefined) throw e;
    const recovered = await recoverReject(queued, state.before, caps, runDeps).catch(() => undefined);
    // Nothing landed (or the re-read failed too): every record is as it was.
    if (recovered === undefined || !recovered.landed) throw e;
    queued.forEach((q, k) => {
      state.outcomes[q.index] = recovered.outcomes[k] ?? "leftAlone";
    });
  }
  return toRejectReport(records, state.outcomes, state.kept);
}

/** Queues the reads Reject this run needs on each located paragraph; comments only for the pids in `commented`. */
function queueRejectReads(found: Map<string, LocatedParagraph>, commented: Set<string>, caps: Capabilities) {
  return new Map(
    [...found].map(([pid, located]) => {
      const { paragraph } = located;
      const read = {
        paragraph,
        check: queueIdentityCheck(located),
        text: queueCanonicalText(paragraph, caps),
        control: paragraph.parentContentControlOrNullObject.load("cannotEdit"),
        changes: paragraph.getTrackedChanges().load("type,text"),
        comments: commented.has(pid) ? paragraph.getComments().load("id") : undefined,
      };
      return [pid, read] as const;
    }),
  );
}

async function rejectBatch(
  ctx: Word.RequestContext,
  sync: Sync,
  records: AppliedRecord[],
  caps: Capabilities,
  state: RejectState,
): Promise<void> {
  // 1. Locate the paragraphs (by id, else by the text the records left) and read their text, lock, tracked changes
  // and comments. A paragraph not found, or not told apart from another, is left alone.
  const pids = [...new Set(records.map((r) => r.pid))];
  const wants = pids.map((pid) => ({ pid, text: textAfterRecords(records.filter((r) => r.pid === pid)) }));
  const found = new Map(
    [...(await locateParagraphsOrText(ctx, sync, caps, wants, "uniqueLocalId"))].flatMap(([pid, located]) =>
      located === "ambiguous" ? [] : [[pid, located] as const],
    ),
  );
  if (found.size === 0) return;
  const commented = new Set(records.filter((r) => r.commentIds.length > 0).map((r) => r.pid));
  const reads = queueRejectReads(found, commented, caps);
  await sync();
  for (const [pid, read] of reads) {
    read.check();
    state.before.set(pid, { text: read.text(), changes: changesOf(read.changes) });
  }

  // 2. Per paragraph, claim the changes of the records whose changes can be told apart from anyone else's; the
  // rest, and every record in a locked paragraph, are left alone. Load the replies of their comments.
  const candidates: (QueuedReject & { replies: Word.CommentReplyCollection[] })[] = [];
  for (const [pid, read] of reads) {
    const before = state.before.get(pid);
    if (!before || (!read.control.isNullObject && read.control.cannotEdit)) continue;
    const mine = records.filter((r) => r.pid === pid);
    const clear = new Set(unambiguousRecords(before.changes, mine));
    const used = new Set<number>();
    for (const record of mine) {
      const claimed = clear.has(record) ? claimChanges(before.changes, record.fingerprints, used) : undefined;
      if (claimed === undefined) continue;
      for (const k of claimed) used.add(k);
      const ids = new Set(record.commentIds);
      const comments = (read.comments?.items ?? []).filter((c) => ids.has(c.id));
      candidates.push({
        index: records.indexOf(record),
        record,
        pid: read.paragraph.uniqueLocalId,
        changes: claimed.flatMap((k) => read.changes.items[k] ?? []),
        comments,
        commentIds: comments.map((c) => c.id),
        replies: comments.map((c) => c.replies.load("id")),
      });
    }
  }
  if (candidates.length === 0) return;
  if (candidates.some((c) => c.replies.length > 0)) await sync();
  // Deleting a comment deletes its replies, which the lawyer wrote: a comment with any is kept.
  const queued = candidates
    .sort((x, y) => x.index - y.index)
    .map(({ replies, ...q }): QueuedReject => {
      const comments = q.comments.filter((_, k) => (replies[k]?.items.length ?? 0) === 0);
      state.kept[q.index] = comments.length < q.comments.length;
      return { ...q, comments, commentIds: comments.map((c) => c.id) };
    });

  // 3. Record by record (so a failed sync cuts at most one record short), delete the comments, then reject the
  // changes: Word may drop a comment along with the insertion it sits on. Then read back.
  for (const q of queued) {
    for (const comment of q.comments) comment.delete();
    for (const change of q.changes) change.reject();
  }
  // Rejecting a paragraph's insertion removes it, and reading a removed paragraph can fail the sync: those are
  // found again by their ids once it has run.
  const rejected = [...new Set(queued.map((q) => q.record.pid))];
  const removed = queued.filter((q) => q.record.kind === "insertParagraph");
  const after = new Map(
    rejected.flatMap((pid) => {
      const read = reads.get(pid);
      if (!read || removed.some((q) => q.record.pid === pid)) return [];
      return [[pid, queueCanonicalText(read.paragraph, caps)] as const];
    }),
  );
  state.queued = queued;
  await sync();
  const reread = removed.length === 0 ? new Map<string, string>() : await readAgain(ctx, sync, removed, caps);
  for (const pid of rejected) {
    const group = queued.filter((q) => q.record.pid === pid);
    // A paragraph gone once its insertion was rejected reads as before it: nothing.
    const text = after.get(pid)?.() ?? reread.get(pid) ?? "";
    const outcome = verifyRejected(state.before.get(pid)?.text, text, group);
    for (const q of group) state.outcomes[q.index] = outcome;
  }
}

/** The canonical text of the queued records' paragraphs that are still there, by their ids now; keyed by record pid. */
async function readAgain(
  ctx: Word.RequestContext,
  sync: Sync,
  queued: QueuedReject[],
  caps: Capabilities,
): Promise<Map<string, string>> {
  const ids = new Map(queued.map((q) => [q.record.pid, q.pid]));
  const byId = await locateParagraphs(ctx, sync, new Set(ids.values()), "uniqueLocalId");
  const reads = [...ids].flatMap(([pid, id]) => {
    const located = byId.get(id);
    if (!located) return [];
    return [{ pid, check: queueIdentityCheck(located), text: queueCanonicalText(located.paragraph, caps) }];
  });
  if (reads.length > 0) await sync();
  return new Map(
    reads.map(({ pid, check, text }) => {
      check();
      return [pid, text()] as const;
    }),
  );
}

/**
 * One paragraph's rejected records. When it read exactly as they left it, it must now read as before them, or the
 * text wasn't restored; once the lawyer has edited it since, there is nothing to compare.
 */
function verifyRejected(before: string | undefined, after: string, group: QueuedReject[]): RejectOutcome {
  const records = group.map((q) => q.record);
  const expected = before === undefined ? undefined : textBeforeRecords(before, records);
  return expected === undefined || after === expected ? "restored" : "unverified";
}

/**
 * After the write sync failed, re-reads the queued records' paragraphs. Word kept the commands queued before the
 * failure, so the records up to some point landed. A record whose changes (counted against the paragraph's changes
 * before rejecting, in queue order) and deleted comments are all gone was rejected, and is verified as usual when
 * every queued record of its paragraph was. Any other record is still in the document, at least in part: left
 * alone. `landed`: any of the queued changes or comments is gone.
 */
async function recoverReject(
  queued: QueuedReject[],
  before: RejectState["before"],
  caps: Capabilities,
  runDeps: RunWordDeps,
): Promise<{ outcomes: RejectOutcome[]; landed: boolean }> {
  return runWord(
    "reject_recover",
    async (ctx, sync) => {
      // Located by their ids now, and keyed by the records' pids as when rejecting.
      const ids = new Map(queued.map((q) => [q.record.pid, q.pid]));
      const byId = await locateParagraphs(ctx, sync, new Set(ids.values()), "uniqueLocalId");
      const found = new Map(
        [...ids].flatMap(([pid, id]) => {
          const located = byId.get(id);
          return located ? [[pid, located] as const] : [];
        }),
      );
      const commented = new Set(queued.filter((q) => q.commentIds.length > 0).map((q) => q.record.pid));
      const reads = queueRejectReads(found, commented, caps);
      if (reads.size > 0) await sync();

      const gone = new Map<string, Map<string, number>>();
      for (const [pid, read] of reads) {
        read.check();
        const counts = new Map<string, number>();
        const count = (change: Change, n: number) =>
          counts.set(fingerprintKey(change), (counts.get(fingerprintKey(change)) ?? 0) + n);
        for (const change of before.get(pid)?.changes ?? []) count(change, 1);
        for (const change of changesOf(read.changes)) count(change, -1);
        gone.set(pid, counts);
      }
      let landed = false;
      const rejected = queued.map((q) => {
        const read = reads.get(q.record.pid);
        const counts = gone.get(q.record.pid);
        if (!read || !counts) {
          // It was found before rejecting: an inserted paragraph is gone once its insertion was rejected.
          const removed = q.record.kind === "insertParagraph";
          landed ||= removed;
          return removed;
        }
        let all = true;
        for (const fingerprint of q.record.fingerprints) {
          const n = counts.get(fingerprintKey(fingerprint)) ?? 0;
          if (n > 0) counts.set(fingerprintKey(fingerprint), n - 1);
          all &&= n > 0;
          landed ||= n > 0;
        }
        const left = new Set((read.comments?.items ?? []).map((c) => c.id));
        for (const id of q.commentIds) {
          all &&= !left.has(id);
          landed ||= !left.has(id);
        }
        return all;
      });
      const outcomes = queued.map((q, k): RejectOutcome => {
        if (!rejected[k]) return "leftAlone";
        const pid = q.record.pid;
        const whole = queued.every((other, j) => other.record.pid !== pid || rejected[j]);
        if (!whole) return "unverified";
        // Rejected with nothing to read: an inserted paragraph that is gone, which reads as before it, nothing.
        const text = reads.get(pid)?.text() ?? "";
        return verifyRejected(
          before.get(pid)?.text,
          text,
          queued.filter((other) => other.record.pid === pid),
        );
      });
      return { outcomes, landed };
    },
    runDeps,
  );
}

/** The paragraphs of highlight targets: by id, else by `baseText`; those not told apart from another are left out. */
async function locateHighlightTargets(
  ctx: Word.RequestContext,
  sync: Sync,
  targets: HighlightTarget[],
  caps: Capabilities,
): Promise<Map<string, LocatedParagraph>> {
  const wants = targets.map(({ pid, baseText, ordinal }) => ({ pid, text: baseText, ordinal }));
  const found = await locateParagraphsOrText(ctx, sync, caps, wants, "uniqueLocalId");
  return new Map([...found].flatMap(([pid, located]) => (located === "ambiguous" ? [] : [[pid, located] as const])));
}

/** Highlights each target whose paragraph (by id, else by its text) still reads as its `baseText`, in one batch. */
async function highlightBatch(
  ctx: Word.RequestContext,
  sync: Sync,
  targets: HighlightTarget[],
  caps: Capabilities,
): Promise<void> {
  const found = await locateHighlightTargets(ctx, sync, targets, caps);
  if (found.size === 0) return;
  const reads = new Map(
    [...found].map(([pid, located]) => {
      const read = { check: queueIdentityCheck(located), text: queueCanonicalText(located.paragraph, caps) };
      return [pid, { ...read, paragraph: located.paragraph }] as const;
    }),
  );
  await sync();
  const searches: { range: SearchRange; hits: Word.RangeCollection }[] = [];
  for (const target of targets) {
    const read = reads.get(target.pid);
    if (!read) continue;
    read.check();
    if (read.text() !== target.baseText) continue;
    for (const range of planHighlight(target) ?? []) searches.push({ range, hits: queueSearch(read.paragraph, range) });
  }
  if (searches.length === 0) return;
  await sync();
  const hits = searches.flatMap(({ range, hits }) => placedHit(range, hits) ?? []);
  if (hits.length === 0) return;
  for (const hit of hits) hit.highlight();
  await sync();
}

/**
 * Removes highlights from the body's whole range, then from each target's ranges that Word still finds in its
 * paragraph (by id, whatever it reads now, else by its `baseText`), in one batch.
 */
async function clearBatch(
  ctx: Word.RequestContext,
  sync: Sync,
  targets: HighlightTarget[],
  caps: Capabilities,
): Promise<void> {
  ctx.document.body.getRange("Whole").removeHighlight();
  if (targets.length === 0) {
    await sync();
    return;
  }
  // The lookup's first sync also sends the removal.
  const found = await locateHighlightTargets(ctx, sync, targets, caps);
  const searches = targets.flatMap((target) => {
    const located = found.get(target.pid);
    if (!located) return [];
    return (planHighlight(target) ?? []).map((range) => ({ range, hits: queueSearch(located.paragraph, range) }));
  });
  if (searches.length === 0) return;
  const checks = [...found.values()].map(queueIdentityCheck);
  await sync();
  for (const check of checks) check();
  const hits = searches.flatMap(({ range, hits }) => placedHit(range, hits) ?? []);
  if (hits.length === 0) return;
  for (const hit of hits) hit.removeHighlight();
  await sync();
}
