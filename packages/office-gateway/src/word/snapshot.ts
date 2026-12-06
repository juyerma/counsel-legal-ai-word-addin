import type { SnapshotParagraph, WordSnapshot } from "@counsel/shared";
import type { Capabilities } from "../capabilities";
import { queueCanonicalText } from "./canonicalText";
import { PAGE_SIZE, pageParagraphs, queueIdentityCheck } from "./locate";
import { headingLevel } from "./outline";

/** The `body.paragraphs` fields a snapshot (and a paragraph read) needs. */
export const PARAGRAPH_SELECT = "uniqueLocalId,styleBuiltIn,style,isListItem,tableNestingLevel";

/** Contract limits (`SnapshotParagraph`) for descriptive fields, which are cut rather than failing the run. */
const STYLE_MAX = 200;
const LIST_STRING_MAX = 50;

export type Details = { text: string; list?: { level: number; listString: string } };

/** Queues a paragraph's canonical text and, for list items, its list facts; call the reader after the next sync. */
export function queueDetails(paragraph: Word.Paragraph, caps: Capabilities): () => Details {
  const text = queueCanonicalText(paragraph, caps);
  const listItem = paragraph.isListItem ? paragraph.listItemOrNullObject.load("level,listString") : undefined;
  return () => ({
    text: text(),
    ...(listItem && !listItem.isNullObject ? { list: { level: listItem.level, listString: listItem.listString } } : {}),
  });
}

type Described = Omit<SnapshotParagraph, "flags">;

function describeParagraph(paragraph: Word.Paragraph, ordinal: number, { text, list }: Details): Described {
  const heading = headingLevel(paragraph.styleBuiltIn, paragraph.style);
  // Most paragraphs are Normal: leaving it out keeps large snapshots small.
  const style = paragraph.styleBuiltIn === "Normal" ? "" : paragraph.style.slice(0, STYLE_MAX);
  return {
    pid: paragraph.uniqueLocalId,
    ordinal,
    text,
    ...(style ? { style } : {}),
    ...(heading === undefined ? {} : { headingLevel: heading + 1 }),
    ...(list ? { listString: list.listString.slice(0, LIST_STRING_MAX), listLevel: list.level } : {}),
    inTable: paragraph.tableNestingLevel > 0,
  };
}

type Marks = { tracked: Set<string>; locked: Set<string>; selectedPids: string[] };

/**
 * Reads which paragraphs hold tracked changes (every paragraph a change spans) or sit in a content control of any
 * type that `cannotEdit`, and the selection. One sync for the collections and the selection, and one more only if
 * there are changes or locked controls.
 */
async function readMarks(ctx: Word.RequestContext, sync: () => Promise<void>): Promise<Marks> {
  const body = ctx.document.body;
  const changes = body.getTrackedChanges().load("type");
  // `body.contentControls` lists rich text controls only; getContentControls (WordApi 1.5) lists every type.
  const controls = body.getContentControls().load("cannotEdit");
  const selection = ctx.document.getSelection();
  selection.load("text");
  const selected = selection.paragraphs.load("uniqueLocalId");
  await sync();

  const changeParagraphs = changes.items.map((c) => c.getRange().paragraphs.load("uniqueLocalId"));
  const lockedParagraphs = controls.items.filter((c) => c.cannotEdit).map((c) => c.paragraphs.load("uniqueLocalId"));
  if (changeParagraphs.length + lockedParagraphs.length > 0) await sync();

  return {
    tracked: new Set(changeParagraphs.flatMap((c) => c.items.map((p) => p.uniqueLocalId))),
    locked: new Set(lockedParagraphs.flatMap((c) => c.items.map((p) => p.uniqueLocalId))),
    // A blank selection is a caret: the lawyer hasn't selected anything.
    selectedPids: selection.text.trim() === "" ? [] : selected.items.map((p) => p.uniqueLocalId),
  };
}

/**
 * Captures the whole body as a `WordSnapshot`: `body.paragraphs` a page at a time (one sync to load each page and
 * one for its canonical text and list facts, never one per paragraph), then one batch for the flags and selection.
 */
export async function captureSnapshot(
  ctx: Word.RequestContext,
  sync: () => Promise<void>,
  caps: Capabilities,
): Promise<WordSnapshot> {
  const described: Described[] = [];
  await pageParagraphs(ctx, sync, PARAGRAPH_SELECT, PAGE_SIZE, async (items, skip) => {
    const pending = items.map((paragraph, i) => ({
      paragraph,
      ordinal: skip + i,
      check: queueIdentityCheck({ paragraph, ordinal: skip + i }),
      details: queueDetails(paragraph, caps),
    }));
    if (pending.length > 0) await sync();
    for (const { paragraph, ordinal, check, details } of pending) {
      check();
      described.push(describeParagraph(paragraph, ordinal, details()));
    }
    return true;
  });
  const { tracked, locked, selectedPids } = await readMarks(ctx, sync);
  return {
    kind: "word",
    paragraphs: described.map((p) => ({
      ...p,
      flags: { trackedChanges: tracked.has(p.pid), lockedControl: locked.has(p.pid) },
    })),
    selectedPids,
  };
}
