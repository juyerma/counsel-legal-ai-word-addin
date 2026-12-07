import type { Capabilities } from "../capabilities";
import { CounselError } from "../errors";
import { queueCanonicalText } from "./canonicalText";
import { refindMissing, type ParagraphWant, type RefindParagraph } from "./refind";

/** Paragraphs per page when paging `body.paragraphs`. */
export const PAGE_SIZE = 400;

export type LocatedParagraph = { paragraph: Word.Paragraph; ordinal: number };

/**
 * Loads `body.paragraphs` a page at a time (one sync per page) and hands each page to `onPage`, which may sync
 * once more for that page and returns `false` to stop early. Stops after the last page.
 */
export async function pageParagraphs(
  ctx: Word.RequestContext,
  sync: () => Promise<void>,
  select: string,
  pageSize: number,
  onPage: (items: Word.Paragraph[], skip: number) => boolean | Promise<boolean>,
): Promise<void> {
  const paragraphs = ctx.document.body.paragraphs;
  for (let skip = 0; ; skip += pageSize) {
    paragraphs.load({ select, top: pageSize, skip });
    await sync();
    const items = paragraphs.items;
    const more = await onPage(items, skip);
    if (!more || items.length < pageSize) return;
  }
}

/**
 * Queues a reload of `uniqueLocalId` on a paragraph found while paging, in the batch the caller syncs next anyway,
 * and returns a check to call after that sync. Paragraphs have no id, so Office.js addresses a collection item
 * by index; a host that addressed the items of a skip page by their index within the page would silently hand
 * back another paragraph's text. The check throws instead.
 */
export function queueIdentityCheck({ paragraph, ordinal }: LocatedParagraph): () => void {
  const expected = paragraph.uniqueLocalId;
  paragraph.load("uniqueLocalId");
  return () => {
    if (paragraph.uniqueLocalId === expected) return;
    throw new CounselError({
      kind: "office",
      officeCode: "ParagraphIndexMismatch",
      retryable: false,
      userMessageKey: "office.generic",
      debug: { ordinal },
    });
  };
}

function withField(select: string, field: string): string {
  const fields = select.split(",").map((f) => f.trim()).filter((f) => f.length > 0);
  return fields.includes(field) ? fields.join(",") : [field, ...fields].join(",");
}

/**
 * Finds paragraphs by `uniqueLocalId` by paging `body.paragraphs` until every pid is found or the document ends,
 * with `select` (plus `uniqueLocalId`) loaded on each. Pids not in the document are absent from the result.
 * Never uses `getParagraphByUniqueLocalId`, which fails the whole batch when an id is gone.
 */
export async function locateParagraphs(
  ctx: Word.RequestContext,
  sync: () => Promise<void>,
  pids: Set<string>,
  select: string,
  pageSize: number = PAGE_SIZE,
): Promise<Map<string, LocatedParagraph>> {
  const found = new Map<string, LocatedParagraph>();
  if (pids.size === 0) return found;
  await pageParagraphs(ctx, sync, withField(select, "uniqueLocalId"), pageSize, (items, skip) => {
    items.forEach((paragraph, i) => {
      const pid = paragraph.uniqueLocalId;
      if (pids.has(pid) && !found.has(pid)) found.set(pid, { paragraph, ordinal: skip + i });
    });
    return found.size < pids.size;
  });
  return found;
}

/** `refound`: found by its text; `paragraph.uniqueLocalId` is the id it has now. */
export type RelocatedParagraph = LocatedParagraph & { refound: boolean };

/**
 * Locates each wanted paragraph by its pid (`locateParagraphs`), keyed by that pid. Only when some pids are missing
 * and have text does it page `body.paragraphs` once more, reading every paragraph's canonical text, to find them
 * by it (`refindMissing`: a paragraph another want names by its id is never re-found for it, and one that several
 * re-find is `"ambiguous"`). A missing pid without text, or whose text is nowhere, is absent. For a pid wanted more
 * than once, its first want counts.
 *
 * `others`: wants of the same operation that are located in another batch. They count as wants when re-finding (a
 * paragraph one of them names by its id is never re-found; one that one of them would re-find is ambiguous) but are
 * never paged for by id nor returned. One with a pid among `wants` is ignored.
 */
export async function locateParagraphsOrText(
  ctx: Word.RequestContext,
  sync: () => Promise<void>,
  caps: Capabilities,
  wants: ParagraphWant[],
  select: string,
  { others = [], pageSize = PAGE_SIZE }: { others?: ParagraphWant[]; pageSize?: number } = {},
): Promise<Map<string, RelocatedParagraph | "ambiguous">> {
  const byPid = firstPerPid(wants);
  const found = await locateParagraphs(ctx, sync, new Set(byPid.keys()), select, pageSize);
  const located = new Map<string, RelocatedParagraph | "ambiguous">(
    [...found].map(([pid, l]) => [pid, { ...l, refound: false }]),
  );
  const missing = withText([...byPid.values()].filter(({ pid }) => !found.has(pid)));
  if (missing.length === 0) return located;

  const elsewhere = [...firstPerPid(others).values()].filter(({ pid }) => !byPid.has(pid));
  // Only the paragraphs reading a wanted text matter, so only those are kept.
  const texts = new Set([...missing, ...withText(elsewhere)].map((w) => w.text));
  const ids = new Set<string>();
  const candidates = new Map<string, RefindParagraph & LocatedParagraph>();
  await pageParagraphs(ctx, sync, withField(select, "uniqueLocalId"), pageSize, async (items, skip) => {
    const pending = items.map((paragraph, i) => ({
      paragraph,
      ordinal: skip + i,
      check: queueIdentityCheck({ paragraph, ordinal: skip + i }),
      text: queueCanonicalText(paragraph, caps),
    }));
    if (pending.length > 0) await sync();
    for (const { paragraph, ordinal, check, text } of pending) {
      check();
      const key = paragraph.uniqueLocalId;
      const read = text();
      ids.add(key);
      if (texts.has(read)) candidates.set(key, { key, text: read, ordinal, paragraph });
    }
    return true;
  });
  const named = elsewhere.filter(({ pid }) => ids.has(pid)).map(({ pid }) => pid);
  const lost = withText(elsewhere.filter(({ pid }) => !ids.has(pid)));
  const taken = new Set([...found.keys(), ...named]);
  for (const [pid, r] of refindMissing([...candidates.values()], [...missing, ...lost], taken)) {
    if (!byPid.has(pid)) continue;
    const c = r.kind === "found" ? candidates.get(r.key) : undefined;
    located.set(pid, c ? { paragraph: c.paragraph, ordinal: c.ordinal, refound: true } : "ambiguous");
  }
  return located;
}

function firstPerPid(wants: ParagraphWant[]): Map<string, ParagraphWant> {
  const byPid = new Map<string, ParagraphWant>();
  for (const want of wants) if (!byPid.has(want.pid)) byPid.set(want.pid, want);
  return byPid;
}

/** The wants that can be re-found: those with text. */
function withText(wants: ParagraphWant[]): (ParagraphWant & { text: string })[] {
  return wants.flatMap(({ pid, text, ordinal }) => (text === undefined || text === "" ? [] : [{ pid, text, ordinal }]));
}
