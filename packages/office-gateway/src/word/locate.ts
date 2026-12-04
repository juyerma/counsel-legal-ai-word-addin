import { CounselError } from "../errors";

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
