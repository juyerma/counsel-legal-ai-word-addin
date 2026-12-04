import {
  hashText,
  type OutlineResult,
  type ParagraphKind,
  type ParagraphRead,
  type ReadParagraphsResult,
  type SearchHit,
  type SearchResult,
  type SelectionResult,
} from "@counsel/shared";
import type { Capabilities } from "../capabilities";
import type { WriteQueue } from "../queue/writeQueue";
import { queueCanonicalText } from "./canonicalText";
import type { CitationOutcome, WordDocumentPort } from "./documentPort";
import { locateParagraphs, PAGE_SIZE, pageParagraphs, queueIdentityCheck, type LocatedParagraph } from "./locate";
import { buildOutline, headingLevel, type OutlineSource } from "./outline";
import { runWord, type RunWordDeps, type WordRunMetrics } from "./runWord";
import { escapeWordSearch, escapeWordSearchPrefix } from "./searchEscape";
import { findMatches, searchSnippet, SNIPPET_MAX } from "./snippet";

export type OfficeWordDocumentDeps = {
  caps: Capabilities;
  queue: WriteQueue;
  /** Defaults to the global `Word.run`, looked up per call. */
  run?: typeof Word.run;
  onRun?: (m: WordRunMetrics) => void;
};

const OUTLINE_SELECT = "uniqueLocalId,styleBuiltIn,style,isListItem";
const READ_SELECT = "uniqueLocalId,styleBuiltIn,style,isListItem,tableNestingLevel";
/** Page size for the per-call pid → ordinal index that search builds. */
const INDEX_PAGE_SIZE = 1000;
const SELECTION_TEXT_MAX = 20_000;

type Details = { text: string; list?: { level: number; listString: string } };

/** Queues a paragraph's canonical text and, for list items, its list facts; call the reader after the next sync. */
function queueDetails(paragraph: Word.Paragraph, caps: Capabilities): () => Details {
  const text = queueCanonicalText(paragraph, caps);
  const listItem = paragraph.isListItem ? paragraph.listItemOrNullObject.load("level,listString") : undefined;
  return () => ({
    text: text(),
    ...(listItem && !listItem.isNullObject ? { list: { level: listItem.level, listString: listItem.listString } } : {}),
  });
}

function paragraphKind(paragraph: Word.Paragraph): ParagraphKind {
  if (headingLevel(paragraph.styleBuiltIn, paragraph.style) !== undefined) return "heading";
  if (paragraph.isListItem) return "listItem";
  if (paragraph.tableNestingLevel > 0) return "tableCell";
  return "body";
}

function toParagraphRead({ paragraph, ordinal }: LocatedParagraph, { text, list }: Details): ParagraphRead {
  const nesting = paragraph.tableNestingLevel;
  return {
    pid: paragraph.uniqueLocalId,
    ordinal,
    text,
    textHash: hashText(text),
    kind: paragraphKind(paragraph),
    ...(list ? { list: { level: list.level, marker: list.listString } } : {}),
    ...(nesting > 0 ? { table: { nesting } } : {}),
  };
}

/** One sync for all of `located` (loaded with READ_SELECT), never one per paragraph. */
async function readLocated(
  located: LocatedParagraph[],
  sync: () => Promise<void>,
  caps: Capabilities,
): Promise<ParagraphRead[]> {
  const pending = located.map((l) => ({
    located: l,
    check: queueIdentityCheck(l),
    details: queueDetails(l.paragraph, caps),
  }));
  if (pending.length > 0) await sync();
  return pending.map(({ located: l, check, details }) => {
    check();
    return toParagraphRead(l, details());
  });
}

/** The snippet for the `nth` hit Word reported in this paragraph, found again in the canonical text. */
function hitSnippet(text: string, query: string, matchCase: boolean, nth: number): string {
  const matches = findMatches(text, query, matchCase);
  const hit = matches[nth] ?? matches.at(-1);
  return hit ? searchSnippet(text, hit.index, hit.length) : text.slice(0, SNIPPET_MAX);
}

export function createOfficeWordDocument(deps: OfficeWordDocumentDeps): WordDocumentPort {
  const { caps, queue } = deps;
  const runDeps: RunWordDeps = { run: deps.run, onRun: deps.onRun };
  const read = <T>(label: string, fn: (ctx: Word.RequestContext, sync: () => Promise<void>) => Promise<T>) =>
    queue.read(label, () => runWord(label, fn, runDeps));

  return {
    getOutline: ({ maxItems }) =>
      read("get_outline", async (ctx, sync): Promise<OutlineResult> => {
        const sources: OutlineSource[] = [];
        let paragraphCount = 0;
        await pageParagraphs(ctx, sync, OUTLINE_SELECT, PAGE_SIZE, async (items, skip) => {
          paragraphCount = skip + items.length;
          const candidates = items.flatMap((paragraph, i) =>
            paragraph.isListItem || headingLevel(paragraph.styleBuiltIn, paragraph.style) !== undefined
              ? [
                  {
                    paragraph,
                    ordinal: skip + i,
                    check: queueIdentityCheck({ paragraph, ordinal: skip + i }),
                    details: queueDetails(paragraph, caps),
                  },
                ]
              : [],
          );
          if (candidates.length > 0) await sync();
          for (const { paragraph, ordinal, check, details } of candidates) {
            check();
            const { text, list } = details();
            sources.push({
              pid: paragraph.uniqueLocalId,
              ordinal,
              text,
              styleBuiltIn: paragraph.styleBuiltIn,
              style: paragraph.style,
              ...(list ? { listLevel: list.level, listString: list.listString } : {}),
            });
          }
          return true;
        });
        return buildOutline(sources, maxItems, paragraphCount);
      }),

    readParagraphs: (args) =>
      read("read_paragraphs", async (ctx, sync): Promise<ReadParagraphsResult> => {
        if ("pids" in args) {
          const found = await locateParagraphs(ctx, sync, new Set(args.pids), READ_SELECT);
          const reads = new Map((await readLocated([...found.values()], sync, caps)).map((r) => [r.pid, r]));
          return { paragraphs: args.pids.map((pid) => reads.get(pid) ?? { pid, missing: true as const }) };
        }
        const { fromOrdinal, count } = args;
        const page = ctx.document.body.paragraphs.load({ select: READ_SELECT, top: count, skip: fromOrdinal });
        await sync();
        const located = page.items.map((paragraph, i) => ({ paragraph, ordinal: fromOrdinal + i }));
        return { paragraphs: await readLocated(located, sync, caps) };
      }),

    searchDocument: ({ query, matchCase, max }) =>
      read("search_document", async (ctx, sync): Promise<SearchResult> => {
        const caseSensitive = matchCase === true;
        const results = ctx.document.body.search(escapeWordSearch(query), { matchCase: caseSensitive });
        results.load({ select: "text", top: max + 1 });
        await sync();
        const truncated = results.items.length > max;
        const hits = results.items.slice(0, max).map((range) => {
          const paragraph = range.paragraphs.getFirst();
          paragraph.load("uniqueLocalId");
          return { paragraph, text: queueCanonicalText(paragraph, caps) };
        });
        if (hits.length === 0) return { hits: [], truncated };
        await sync();

        const located = await locateParagraphs(
          ctx,
          sync,
          new Set(hits.map((h) => h.paragraph.uniqueLocalId)),
          "uniqueLocalId",
          INDEX_PAGE_SIZE,
        );
        const seen = new Map<string, number>();
        const out: SearchHit[] = [];
        for (const { paragraph, text } of hits) {
          const pid = paragraph.uniqueLocalId;
          const nth = seen.get(pid) ?? 0;
          seen.set(pid, nth + 1);
          const ordinal = located.get(pid)?.ordinal;
          // A hit outside body.paragraphs (e.g. in a text box) has no ordinal to report.
          if (ordinal === undefined) continue;
          out.push({ pid, ordinal, snippet: hitSnippet(text(), query, caseSensitive, nth) });
        }
        return { hits: out, truncated };
      }),

    getSelection: () =>
      read("get_selection", async (ctx, sync): Promise<SelectionResult> => {
        const selection = ctx.document.getSelection();
        selection.load("text");
        const paragraphs = selection.paragraphs.load("uniqueLocalId");
        await sync();
        const text = selection.text;
        return {
          pids: paragraphs.items.map((p) => p.uniqueLocalId),
          text: text.slice(0, SELECTION_TEXT_MAX),
          truncated: text.length > SELECTION_TEXT_MAX,
        };
      }),

    selectCitation: (pid, quote) =>
      read("select_citation", async (ctx, sync): Promise<CitationOutcome> => {
        const located = (await locateParagraphs(ctx, sync, new Set([pid]), "uniqueLocalId")).get(pid);
        if (!located) return "missing";
        const { paragraph } = located;
        const check = queueIdentityCheck(located);
        const readText = queueCanonicalText(paragraph, caps);
        await sync();
        check();
        const quoted = quote.length > 0 && readText().includes(quote);
        if (quoted) {
          const matches = paragraph.search(escapeWordSearchPrefix(quote), { matchCase: true });
          matches.load({ select: "text", top: 1 });
          await sync();
          const hit = matches.items[0];
          if (hit) {
            hit.select();
            if (caps.word?.highlight) hit.highlight();
            await sync();
            return "selected";
          }
        }
        // The quote is gone (or Word's search couldn't place it): show the whole paragraph instead.
        paragraph.select();
        await sync();
        return quoted || quote.length === 0 ? "selected" : "textChanged";
      }),
  };
}
