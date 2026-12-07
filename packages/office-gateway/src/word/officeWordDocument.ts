import type { Capabilities } from "../capabilities";
import type { WriteQueue } from "../queue/writeQueue";
import { queueCanonicalText } from "./canonicalText";
import type { CitationOutcome, WordDocumentPort } from "./documentPort";
import { locateParagraphsOrText, queueIdentityCheck } from "./locate";
import { runWord, type RunWordDeps, type WordRunMetrics } from "./runWord";
import { escapeWordSearch, escapeWordSearchPrefix, WORD_SEARCH_MAX } from "./searchEscape";
import { captureSnapshot } from "./snapshot";

export type OfficeWordDocumentDeps = {
  caps: Capabilities;
  queue: WriteQueue;
  /** Defaults to the global `Word.run`, looked up per call. */
  run?: typeof Word.run;
  onRun?: (m: WordRunMetrics) => void;
};

export function createOfficeWordDocument(deps: OfficeWordDocumentDeps): WordDocumentPort {
  const { caps, queue } = deps;
  const runDeps: RunWordDeps = { run: deps.run, onRun: deps.onRun };
  const read = <T>(label: string, fn: (ctx: Word.RequestContext, sync: () => Promise<void>) => Promise<T>) =>
    queue.read(label, () => runWord(label, fn, runDeps));

  return {
    captureSnapshot: () => read("capture_snapshot", (ctx, sync) => captureSnapshot(ctx, sync, caps)),

    selectCitation: (pid, quote, want) =>
      read("select_citation", async (ctx, sync): Promise<CitationOutcome> => {
        const wants = [{ pid, ...want }];
        const located = (await locateParagraphsOrText(ctx, sync, caps, wants, "uniqueLocalId")).get(pid);
        if (located === undefined || located === "ambiguous") {
          return want === undefined ? selectOnlyMatch(ctx, sync, quote, caps) : "missing";
        }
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

/**
 * Selects (and highlights, where Word can) `quote` where it is the body's only match; `missing` when it has none or
 * several, or is longer than Word searches.
 */
async function selectOnlyMatch(
  ctx: Word.RequestContext,
  sync: () => Promise<void>,
  quote: string,
  caps: Capabilities,
): Promise<CitationOutcome> {
  const search = escapeWordSearch(quote);
  if (quote.length === 0 || search.length > WORD_SEARCH_MAX) return "missing";
  const matches = ctx.document.body.search(search, { matchCase: true });
  matches.load({ select: "text", top: 2 });
  await sync();
  const [only, another] = matches.items;
  if (only === undefined || another !== undefined) return "missing";
  only.select();
  if (caps.word?.highlight) only.highlight();
  await sync();
  return "selected";
}
