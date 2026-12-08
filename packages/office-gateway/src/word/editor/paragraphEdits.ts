/**
 * Inserting and deleting whole paragraphs as tracked changes in Word: each paragraph target runs alone in its own
 * `Word.run` (located with the rest of its apply call), is read back, and is re-read after a failed sync (but for an
 * inserted paragraph's list and style, which are best effort). Also what Reject this run does differently for an
 * inserted paragraph, which rejecting its insertion removes.
 */
import type { Capabilities } from "../../capabilities";
import { toCounselError } from "../../errors";
import { queueCanonicalText } from "../canonicalText";
import { locateParagraphs, queueIdentityCheck } from "../locate";
import { runWord, type RunWordDeps } from "../runWord";
import {
  failed,
  fingerprintsOf,
  locateGroup,
  newChanges,
  writeFailure,
  type ApplyCall,
  type Sync,
  type TrackingMode,
} from "./applyShared";
import {
  holdsLineBreak,
  keyCountsOf,
  type AppliedRecord,
  type ApplyResult,
  type ChangeFingerprint,
  type ParagraphTarget,
} from "./editorPort";

/** How many paragraphs on its side of the anchor an insert reads for its own text before writing. */
export const INSERT_SCAN = 10;

type InsertTarget = Extract<ParagraphTarget, { kind: "insertParagraph" }>;
type DeleteTarget = Extract<ParagraphTarget, { kind: "deleteParagraph" }>;

/** A paragraph target that reached its write sync. */
type ParagraphWrite = {
  target: ParagraphTarget;
  /**
   * The id now of the paragraph it was written next to: for an insert after, the paragraph it went after (the
   * anchor, or the paragraph this call last inserted after it); for an insert before, the anchor; for a delete, the
   * paragraph deleted.
   */
  pid: string;
  /** The paragraph to delete's tracked changes before writing (none for an insert). */
  before: ChangeFingerprint[];
  /** The ids of the paragraph to delete's comments before writing, read only for a target with a comment. */
  commentsBefore?: string[];
};

type ParagraphState = { result?: ApplyResult; userMode?: TrackingMode; write?: ParagraphWrite };

/**
 * Applies a paragraph target in its own `Word.run`; if a sync fails once writing has started, re-reads what landed.
 * A failed sync giving an inserted paragraph its list and style is no such failure: the insert is read back as usual.
 */
export async function applyParagraph(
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
  const result = state.result ?? failed(target, "office_error");
  if (result.status === "applied" && target.kind === "insertParagraph" && target.position === "after") {
    call.insertedAfter.set(target.pid, result.record.pid);
  }
  return result;
}

function isLocked(control: Word.ContentControl): boolean {
  return !control.isNullObject && control.cannotEdit;
}

/** Queues a load of the up to `INSERT_SCAN` paragraphs after (or before) the one at `ordinal` in the body. */
function queueScan(
  ctx: Word.RequestContext,
  ordinal: number,
  after: boolean,
): { paragraphs: Word.ParagraphCollection; skip: number } | undefined {
  const skip = after ? ordinal + 1 : Math.max(0, ordinal - INSERT_SCAN);
  const top = after ? INSERT_SCAN : ordinal - skip;
  if (top === 0) return undefined;
  return { paragraphs: ctx.document.body.paragraphs.load({ select: "uniqueLocalId", skip, top }), skip };
}

/**
 * Inserts a tracked paragraph next to the anchor: "after" it as the paragraph before the next one, because on Mac
 * `insertParagraph(…, "After")` hands the anchor's id to the new paragraph (probe). A later insert after the same
 * anchor in one call goes after the one before it, and one before the anchor goes right before it, so suggestions
 * keep their order. Not placed after the last paragraph or next to a table. A conflict when any of the
 * `INSERT_SCAN` paragraphs on its side already reads its text (an earlier apply landed), or when the anchor was
 * found again by its text and no longer reads it; an anchor found by its id may have changed, as an insert writes
 * over nobody's text. The insert is its own sync; the anchor's style, then its list and level, follow in later
 * ones (`layOut`), so a failure there leaves it applied, unverified, and its record. Verified also needs the new
 * paragraph to read back in the anchor's list at its level (through a fresh object, `placedAs`), and in its style
 * (or "List Paragraph", which joining a list gives it on Mac).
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
  const after = target.position === "after";
  // 1. Locate the anchor, and the paragraph this call last inserted after it, if any.
  const located = (await locateGroup(ctx, sync, [target], call, caps)).get(target.pid);
  if (located === undefined) {
    state.result = { suggestionId, status: "conflict" };
    return;
  }
  const anchor = located.paragraph;
  const previous = after ? call.insertedAfter.get(target.pid) : undefined;
  const placed =
    previous === undefined
      ? undefined
      : (await locateParagraphs(ctx, sync, new Set([previous]), "uniqueLocalId")).get(previous);
  const reference = placed?.paragraph ?? anchor;

  // 2. Read the anchor's text, style, list, table and lock; the neighbour the new paragraph goes next to; the
  // paragraphs on the insert side; and the user's tracking mode.
  const doc = ctx.document;
  doc.load("changeTrackingMode");
  const checks = [located, ...(placed ? [placed] : [])].map(queueIdentityCheck);
  const anchorText = queueCanonicalText(anchor, caps);
  anchor.load("style,styleBuiltIn,tableNestingLevel");
  const list = anchor.listOrNullObject.load("id");
  const listItem = anchor.listItemOrNullObject.load("level");
  const control = anchor.parentContentControlOrNullObject.load("cannotEdit");
  const neighbour = after ? reference.getNextOrNullObject() : anchor.getPreviousOrNullObject();
  neighbour.load("tableNestingLevel");
  const scan = queueScan(ctx, located.ordinal, after);
  await sync();
  for (const check of checks) check();
  const userMode = doc.changeTrackingMode;
  state.userMode = userMode;
  const live = anchorText();
  if (anchor.uniqueLocalId !== target.pid && live !== target.baseText) {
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

  // 3. Read the scanned paragraphs' text, and the next paragraph's lock when the new paragraph goes at its start.
  // Only now that the neighbour is known to exist: a method called on a null object may fail the sync.
  const near = (scan?.paragraphs.items ?? []).map((paragraph, i) => ({
    check: queueIdentityCheck({ paragraph, ordinal: (scan?.skip ?? 0) + i }),
    text: queueCanonicalText(paragraph, caps),
  }));
  const nextControl = after ? neighbour.parentContentControlOrNullObject.load("cannotEdit") : undefined;
  if (near.length > 0 || nextControl !== undefined) await sync();
  for (const { check } of near) check();
  if (nextControl !== undefined && isLocked(nextControl)) {
    state.result = { suggestionId, status: "blocked", reason: "locked" };
    return;
  }
  // An earlier apply of it landed, though its status may have been lost: never a second copy.
  if (near.some(({ text }) => text() === target.text)) {
    state.result = { suggestionId, status: "conflict" };
    return;
  }

  // 4. Insert as a tracked change, restore the user's mode in the same batch, then comment on the new paragraph.
  // Read the style and list it took on from the paragraph it went before.
  doc.changeTrackingMode = "TrackAll";
  const created = (after ? neighbour : anchor).insertParagraph(target.text, "Before");
  doc.changeTrackingMode = userMode;
  const comment =
    target.comment === undefined ? undefined : created.getRange("Whole").insertComment(target.comment).load("id");
  created.load("uniqueLocalId,style,styleBuiltIn");
  const createdList = created.listOrNullObject.load("id");
  const createdItem = created.listItemOrNullObject.load("level");
  state.write = { target, pid: (after ? reference : anchor).uniqueLocalId, before: [] };
  await sync();
  const commentId = comment?.id;

  // 5. Give it the anchor's style, then the anchor's list and level.
  const to = listPlace(list, listItem);
  const now = listPlace(createdList, createdItem);
  const layout = await layOut(sync, created, now, to, anchor);

  // 6. Read back the new paragraph, its style, and the anchor. When a list is involved, its list placement is read
  // through a fresh object found by its id (`placedAs`), whose lookup's first sync sends these reads too.
  const text = queueCanonicalText(created, caps);
  const changes = created.getTrackedChanges().load("type,text");
  created.load("style,styleBuiltIn");
  const anchorAfter = queueCanonicalText(anchor, caps);
  const listed = layout !== undefined && (now !== undefined || to !== undefined);
  const inPlace = listed ? await placedAs(ctx, sync, created.uniqueLocalId, to) : true;
  if (!listed) await sync();
  // The paragraph is new: every tracked change in it is Counsel's.
  const landed = fingerprintsOf(changes);
  const verified =
    layout !== undefined &&
    inPlace &&
    styledAs(created, anchor, layout.listCalled) &&
    text() === target.text &&
    anchorAfter() === live &&
    (target.comment === undefined || commentId !== undefined);
  const commentIds = commentId === undefined ? [] : [commentId];
  state.result = paragraphApplied(target, verified, created.uniqueLocalId, {
    fingerprints: landed,
    commentIds,
    changes: landed,
  });
}

/** The list a paragraph is in and its level there; `undefined` when it isn't a list item. */
type ListPlace = { id: number; level: number } | undefined;

/** From a paragraph's loaded `listOrNullObject` and `listItemOrNullObject`. */
function listPlace(list: Word.List, item: Word.ListItem): ListPlace {
  return list.isNullObject || item.isNullObject ? undefined : { id: list.id, level: item.level };
}

function samePlace(a: ListPlace, b: ListPlace): boolean {
  return a === undefined || b === undefined ? a === b : a.id === b.id && a.level === b.level;
}

/**
 * Whether the paragraph with id `pid` reads back in the list place `to` (a list item in that list at that level,
 * or no list item when `to` is `undefined`), read through a fresh object found in `body.paragraphs` by its id. On
 * Word for Mac (16.120), the object `insertParagraph` returned reads `isListItem` true after `attachToList` but its
 * `listItemOrNullObject` as a null object, while a fresh object reads its level (probes). `false` when it is gone.
 */
async function placedAs(ctx: Word.RequestContext, sync: Sync, pid: string, to: ListPlace): Promise<boolean> {
  const located = (await locateParagraphs(ctx, sync, new Set([pid]), "isListItem")).get(pid);
  if (located === undefined) return false;
  const check = queueIdentityCheck(located);
  const list = located.paragraph.listOrNullObject.load("id");
  const item = located.paragraph.listItemOrNullObject.load("level");
  await sync();
  check();
  return located.paragraph.isListItem === (to !== undefined) && samePlace(listPlace(list, item), to);
}

function hasStyleOf(paragraph: Word.Paragraph, anchor: Word.Paragraph): boolean {
  return anchor.styleBuiltIn === "Other"
    ? paragraph.style === anchor.style
    : paragraph.styleBuiltIn === anchor.styleBuiltIn;
}

/**
 * Whether the new paragraph reads in the anchor's style, or in "List Paragraph" once a list call ran: on Word for
 * Mac (16.120) `attachToList` sets it, and setting the style back would take the paragraph out of the list (probes).
 */
function styledAs(created: Word.Paragraph, anchor: Word.Paragraph, listCalled: boolean): boolean {
  return hasStyleOf(created, anchor) || (listCalled && created.styleBuiltIn === "ListParagraph");
}

/**
 * Gives the paragraph just inserted (`created`, in the list `now` and the style it took on) the anchor's style,
 * then the anchor's list and level (`to`), in syncs after the insert's and in the user's tracking mode (the
 * paragraph is a tracked insertion already). On Word for Mac (16.120, probes) a paragraph inserted before a list
 * item doesn't take on its list, `attachToList` sets "List Paragraph", and setting a list item's style takes it out
 * of its list. So the style goes first, when it differs, and never after a list call, and the list is placed from
 * what the paragraph reads once styled: attached when in no list; its level set when in the anchor's list; out of
 * another list (or any, when the anchor is in none) in a sync of its own, then attached. `undefined` when a sync
 * failed, and nothing is retried; otherwise whether a list call ran.
 */
async function layOut(
  sync: Sync,
  created: Word.Paragraph,
  now: ListPlace,
  to: ListPlace,
  anchor: Word.Paragraph,
): Promise<{ listCalled: boolean } | undefined> {
  const styled = hasStyleOf(created, anchor);
  if (styled && now === undefined && to === undefined) return { listCalled: false };
  try {
    if (!styled) {
      if (anchor.styleBuiltIn === "Other") created.style = anchor.style;
      else created.styleBuiltIn = anchor.styleBuiltIn;
    }
    const list = created.listOrNullObject.load("id");
    const item = created.listItemOrNullObject.load("level");
    await sync();
    let from = listPlace(list, item);
    let listCalled = false;
    if (from !== undefined && from.id !== to?.id) {
      created.detachFromList();
      await sync();
      from = undefined;
      listCalled = true;
    }
    if (to === undefined || (from !== undefined && from.level === to.level)) return { listCalled };
    if (from === undefined) created.attachToList(to.id, to.level);
    else created.listItemOrNullObject.level = to.level;
    await sync();
    return { listCalled: true };
  } catch {
    return undefined;
  }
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
 * An insert landed when the paragraph on its side of the one it was written next to reads its text (no paragraph
 * near it did before writing); a delete landed when its paragraph reads `""`. Either is applied, unverified;
 * otherwise it failed (or is blocked when Word refused the writes).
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
export function paragraphApplied(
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

/**
 * Whether rejecting the record's changes removes its paragraph: Counsel inserted it, so rejecting the insertion
 * takes the paragraph away with every comment on it, replies included.
 */
export function removedByReject(record: AppliedRecord): boolean {
  return record.kind === "insertParagraph";
}

/**
 * Whether rejecting the record would remove a comment that isn't one of its own: `commentIds` are the comments on
 * its paragraph, and an inserted paragraph goes with all of them, so one the lawyer added there leaves it alone.
 */
export function removesOthersComments(record: AppliedRecord, commentIds: string[]): boolean {
  return removedByReject(record) && commentIds.some((id) => !record.commentIds.includes(id));
}

/**
 * The canonical text of paragraphs whose insertion was just rejected, found again by their ids now (`ids`: record
 * pid → id), keyed by record pid; one Word removed is absent. Read only after the sync that rejected them, as
 * reading a removed paragraph can fail a sync.
 */
export async function readAfterRemoval(
  ctx: Word.RequestContext,
  sync: Sync,
  ids: Map<string, string>,
  caps: Capabilities,
): Promise<Map<string, string>> {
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
