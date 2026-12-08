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
  bodyChangesInside,
  failed,
  fingerprintsOf,
  joinedTextIs,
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
 * ones, so a failure there leaves it applied, unverified, and its record. Next to a list item, that layout and
 * its read-back go through fresh objects found by the new paragraph's id (`layOut`, `laidOutAs`): on Mac the
 * object `insertParagraph` returned misreads its list. Verified also needs the new paragraph to read back in the
 * anchor's list at its level, and in its style (or "List Paragraph", which joining a list gives it on Mac).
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
  neighbour.load("tableNestingLevel,isListItem");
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
  doc.changeTrackingMode = "TrackAll";
  const created = (after ? neighbour : anchor).insertParagraph(target.text, "Before");
  doc.changeTrackingMode = userMode;
  const comment =
    target.comment === undefined ? undefined : created.getRange("Whole").insertComment(target.comment).load("id");
  created.load("uniqueLocalId,style,styleBuiltIn");
  state.write = { target, pid: (after ? reference : anchor).uniqueLocalId, before: [] };
  await sync();
  const commentId = comment?.id;
  const pid = created.uniqueLocalId;

  // 5. Give it the anchor's style, then the anchor's list and level. Only a paragraph inserted next to a list item
  // (the anchor, or the paragraph it went before) can need a list call.
  const to = listPlace(list, listItem);
  const nearList = to !== undefined || (after && neighbour.isListItem);
  const layout = nearList ? await layOut(ctx, sync, pid, to, anchor) : await restyle(sync, created, anchor);

  // 6. Read back the new paragraph and the anchor, and the new paragraph's style and list. Next to a list item, the
  // latter through a fresh object found by its id (`laidOutAs`), whose lookup's first sync sends the other reads.
  const text = queueCanonicalText(created, caps);
  const changes = created.getTrackedChanges().load("type,text");
  const anchorAfter = queueCanonicalText(anchor, caps);
  let laidOut: boolean;
  if (layout !== undefined && nearList) {
    laidOut = await laidOutAs(ctx, sync, pid, to, anchor, layout.listCalled);
  } else {
    created.load("style,styleBuiltIn");
    await sync();
    laidOut = layout !== undefined && hasStyleOf(created, anchor);
  }
  // The paragraph is new: every tracked change in it is Counsel's.
  const landed = fingerprintsOf(changes);
  const verified =
    laidOut &&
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

function hasStyleOf(paragraph: Word.Paragraph, anchor: Word.Paragraph): boolean {
  return anchor.styleBuiltIn === "Other"
    ? paragraph.style === anchor.style
    : paragraph.styleBuiltIn === anchor.styleBuiltIn;
}

function setStyleOf(paragraph: Word.Paragraph, anchor: Word.Paragraph): void {
  if (anchor.styleBuiltIn === "Other") paragraph.style = anchor.style;
  else paragraph.styleBuiltIn = anchor.styleBuiltIn;
}

/** Whether a layout failed (`undefined`), or ran a list call. */
type Layout = { listCalled: boolean } | undefined;

/**
 * Gives a new paragraph inserted next to no list item the anchor's style, when it differs, through the object
 * `insertParagraph` returned, whose style reads and writes hold on Mac (probe A).
 */
async function restyle(sync: Sync, created: Word.Paragraph, anchor: Word.Paragraph): Promise<Layout> {
  if (hasStyleOf(created, anchor)) return { listCalled: false };
  try {
    setStyleOf(created, anchor);
    await sync();
    return { listCalled: false };
  } catch {
    return undefined;
  }
}

/**
 * Gives the new paragraph (id `pid`, inserted next to a list item) the anchor's style, then the anchor's list and
 * level (`to`), in syncs after the insert's and in the user's tracking mode (the paragraph is a tracked insertion
 * already). Everything goes through a fresh object found in `body.paragraphs` by its id, its identity checked
 * before anything is written through it: on Word for Mac (16.120) the object `insertParagraph` returned reads
 * `isListItem` true and a null list item whether or not it is in a list, and fails a level written through it
 * (probes A, B and D). There, too, `attachToList` sets "List Paragraph" and setting a list item's style takes it out
 * of its list, so the style goes first, when it differs, and never after a list call; then the list is placed from
 * what the paragraph reads once styled (`isListItem`, list id and level): attached when in no list; its level set
 * when in the anchor's list; out of any other list (or of any, when the anchor is in none) in a sync of its own,
 * then attached. `undefined` when a sync failed or it is gone, and nothing is retried.
 */
async function layOut(
  ctx: Word.RequestContext,
  sync: Sync,
  pid: string,
  to: ListPlace,
  anchor: Word.Paragraph,
): Promise<Layout> {
  try {
    const located = (await locateParagraphs(ctx, sync, new Set([pid]), "style,styleBuiltIn")).get(pid);
    if (located === undefined) return undefined;
    const { paragraph } = located;
    const check = queueIdentityCheck(located);
    const styled = hasStyleOf(paragraph, anchor);
    if (!styled) {
      await sync();
      check();
      setStyleOf(paragraph, anchor);
    }
    paragraph.load("isListItem");
    const list = paragraph.listOrNullObject.load("id");
    const item = paragraph.listItemOrNullObject.load("level");
    await sync();
    if (styled) check();
    let from = paragraph.isListItem ? listPlace(list, item) : undefined;
    let listCalled = false;
    if (paragraph.isListItem && (from === undefined || from.id !== to?.id)) {
      paragraph.detachFromList();
      await sync();
      from = undefined;
      listCalled = true;
    }
    if (to === undefined || (from !== undefined && from.level === to.level)) return { listCalled };
    if (from === undefined) paragraph.attachToList(to.id, to.level);
    else paragraph.listItemOrNullObject.level = to.level;
    await sync();
    return { listCalled: true };
  } catch {
    return undefined;
  }
}

/**
 * Whether the new paragraph (id `pid`) reads back laid out as the anchor, through another fresh object found by its
 * id after the layout: in the list place `to` (a list item in that list at that level, or none when `to` is
 * `undefined`), and in the anchor's style, or in "List Paragraph" once a list call ran (on Mac `attachToList` sets
 * it, and setting the style back would take the paragraph out of the list). `false` when it is gone.
 */
async function laidOutAs(
  ctx: Word.RequestContext,
  sync: Sync,
  pid: string,
  to: ListPlace,
  anchor: Word.Paragraph,
  listCalled: boolean,
): Promise<boolean> {
  const located = (await locateParagraphs(ctx, sync, new Set([pid]), "isListItem,style,styleBuiltIn")).get(pid);
  if (located === undefined) return false;
  const { paragraph } = located;
  const check = queueIdentityCheck(located);
  const list = paragraph.listOrNullObject.load("id");
  const item = paragraph.listItemOrNullObject.load("level");
  await sync();
  check();
  const styled = hasStyleOf(paragraph, anchor) || (listCalled && paragraph.styleBuiltIn === "ListParagraph");
  return paragraph.isListItem === (to !== undefined) && samePlace(listPlace(list, item), to) && styled;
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

  // 3. Read the same paragraph back: its deletion through the body when its own list leaves it out (Mac).
  const textAfter = queueCanonicalText(paragraph, caps);
  const changesAfter = paragraph.getTrackedChanges().load("type,text");
  await sync();
  const listed = fingerprintsOf(changesAfter);
  const landed = await deletedParagraphChanges(ctx, sync, paragraph, target, before, listed, textAfter());
  const verified = textAfter() === "" && landed.found && (target.comment === undefined || commentId !== undefined);
  const commentIds = commentId === undefined ? [] : [commentId];
  state.result = paragraphApplied(target, verified, pid, {
    fingerprints: landed.fingerprints,
    commentIds,
    changes: landed.changes,
  });
}

/**
 * What deleting a paragraph wrote: `fingerprints` to record, among the paragraph's tracked `changes` (for the
 * record's counts); `found` is false when the deletion it made couldn't be told apart, through the paragraph's own
 * list or the body.
 */
type DeleteReadBack = { fingerprints: ChangeFingerprint[]; changes: ChangeFingerprint[]; found: boolean };

/**
 * What deleting `target`'s paragraph wrote: the changes its own `getTrackedChanges()` `listed` beyond `before`.
 * When those hold no `Deleted` change though the paragraph reads `""` (`text`), the body's changes inside it beyond
 * `before` instead (`bodyChangesInside`: on Mac its own list can leave its deletion out): their `Deleted` changes,
 * counted among every body change inside it, but only when their texts, joined, are the paragraph's text before the
 * delete (`baseText`, a trailing paragraph mark allowed). `before` can come from the same list Mac gets wrong, so
 * another new-looking change there could be a co-author's; a deletion the paragraph already held is in `before`
 * and outside its text. Otherwise, or when the body read fails, the paragraph's own list stands, `found` false, and
 * nothing is retried: the delete landed either way.
 */
async function deletedParagraphChanges(
  ctx: Word.RequestContext,
  sync: Sync,
  paragraph: Word.Paragraph,
  target: DeleteTarget,
  before: ChangeFingerprint[],
  listed: ChangeFingerprint[],
  text: string,
): Promise<DeleteReadBack> {
  const own = { fingerprints: newChanges(before, listed), changes: listed };
  const found = own.fingerprints.some((c) => c.type === "Deleted");
  if (text !== "" || found) return { ...own, found };
  let inside: ChangeFingerprint[];
  try {
    const body = await bodyChangesInside(ctx, sync, new Map([["deleted", paragraph]]));
    inside = fingerprintsOf({ items: body.get("deleted") ?? [] });
  } catch {
    return { ...own, found: false };
  }
  const deleted = newChanges(before, inside).filter((c) => c.type === "Deleted");
  return joinedTextIs(deleted, target.baseText)
    ? { fingerprints: deleted, changes: inside, found: true }
    : { ...own, found: false };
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
        const deleted = await deletedParagraphChanges(ctx, sync, paragraph, target, w.before, landed, "");
        return paragraphApplied(target, false, w.pid, {
          fingerprints: deleted.fingerprints,
          commentIds,
          changes: deleted.changes,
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
