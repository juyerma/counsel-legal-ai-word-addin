import { attempt, errorCode, round, serializeError } from "../../core/errors";
import { yieldToEventLoop } from "../../core/office";
import { stats } from "../../core/text";
import { insertScratch } from "../fixtures";
import { has, setTracking, withPartialData, wordProbe } from "../util";

export const perfSyncProbe = wordProbe({
  id: "word.perf.sync",
  title: "Round-trip cost: empty syncs and a 400-paragraph load",
  group: "Word · performance",
  async run() {
    return Word.run(async (context) => {
      const times: number[] = [];
      // Deliberately measured loop of empty round trips.
      for (let i = 0; i < 20; i++) {
        const t = performance.now();
        await context.sync();
        times.push(performance.now() - t);
      }
      const ps = context.document.body.paragraphs;
      ps.load({ select: has.ids() ? "uniqueLocalId,text" : "text", top: 400 });
      const t0 = performance.now();
      await context.sync();
      const loadMs = round(performance.now() - t0);
      const chars = ps.items.reduce((n, p) => n + p.text.length, 0);
      const s = stats(times);
      return {
        status: "info",
        summary: `empty sync p50 ${s?.p50 ?? "-"} ms / p95 ${s?.p95 ?? "-"} ms; load ${ps.items.length} paragraphs in ${loadMs} ms`,
        data: { emptySyncMs: s, raw: times.map((t) => round(t)), paragraphLoad: { count: ps.items.length, chars, ms: loadMs } },
      };
    });
  },
});

// ---------- perf.capture (heavy) ----------

const TOTAL = 3000;
const CHUNK = 500;
const PHRASES = [
  "The Licensee shall indemnify and hold harmless the Licensor",
  "from and against any and all losses, damages, liabilities, costs and expenses",
  "arising out of or in connection with any breach of this Agreement",
  "provided that such obligation shall not apply to the extent caused by gross negligence",
  "notwithstanding anything to the contrary contained herein",
  "subject to the limitations set out in Clause 14",
  "within thirty (30) days of receipt of a valid invoice",
  "and the Parties agree that time shall be of the essence",
  "including reasonable attorneys’ fees and court costs",
  "save as expressly provided in this Schedule",
  "and any such notice shall be given in writing to the address set out above",
  "without prejudice to any other rights or remedies available at law or in equity",
];

function mulberry32(seed: number): () => number {
  let a = seed;
  return () => {
    a = (a + 0x6d2b79f5) | 0;
    let t = Math.imul(a ^ (a >>> 15), 1 | a);
    t = (t + Math.imul(t ^ (t >>> 7), 61 | t)) ^ t;
    return ((t ^ (t >>> 14)) >>> 0) / 4294967296;
  };
}

/** Generated paragraphs start with "§<n>. " so cleanup can sweep them if the range delete fails. */
function legalParagraph(i: number, rnd: () => number): string {
  const target = 80 + Math.floor(rnd() * 520);
  let s = `§${i + 1}. `;
  while (s.length < target) s += `${PHRASES[Math.floor(rnd() * PHRASES.length)] ?? ""}, `;
  return `${s.slice(0, target).replace(/[ ,]+$/, "")}.`;
}

const RICH_SELECT = "uniqueLocalId,text,style,styleBuiltIn,isListItem,tableNestingLevel";

function isPayloadError(e: unknown): boolean {
  return /PayloadSizeLimitExceeded/i.test(errorCode(e)) || /PayloadSizeLimitExceeded/i.test(serializeError(e).debugInfo?.code ?? "");
}

interface PageRecord {
  skip: number;
  top: number;
  n: number;
  ms: number[];
}

/** Pages through body paragraphs; one Word.run per page, halving `top` on payload-size errors. */
async function capture(rich: boolean): Promise<Record<string, unknown>> {
  let top = 400;
  let skip = 0;
  const pages: PageRecord[] = [];
  const payloadErrors: Array<{ skip: number; top: number; stage: string; code: string; payload: boolean }> = [];
  const t0 = performance.now();
  let paragraphs = 0;
  // Deliberately sequential page loop: each page is its own measured batch.
  for (;;) {
    const page = await Word.run(async (context) => {
      const coll = context.document.body.paragraphs;
      coll.load({ select: rich ? RICH_SELECT : "uniqueLocalId,text", top, skip });
      const a = performance.now();
      try {
        await context.sync();
      } catch (e) {
        return { ok: false as const, stage: "load", error: e };
      }
      const ms = [round(performance.now() - a)];
      const items = coll.items;
      if (rich && items.length) {
        for (const p of items) {
          p.getTrackedChanges().load("items/type");
          p.inlinePictures.load("items/width");
          p.footnotes.load("items");
          p.fields.load("items");
          p.parentContentControlOrNullObject.load("cannotEdit");
        }
        const b = performance.now();
        try {
          await context.sync();
        } catch (e) {
          return { ok: false as const, stage: "details", error: e };
        }
        ms.push(round(performance.now() - b));
      }
      return { ok: true as const, n: items.length, ms };
    });
    if (!page.ok) {
      const payload = isPayloadError(page.error);
      payloadErrors.push({ skip, top, stage: page.stage, code: errorCode(page.error), payload });
      if (payload && top > 25) {
        top = Math.floor(top / 2);
        continue;
      }
      return { aborted: true, lastError: serializeError(page.error), pages, payloadErrors, paragraphs, totalMs: round(performance.now() - t0) };
    }
    if (!page.n) break;
    pages.push({ skip, top, n: page.n, ms: page.ms });
    paragraphs += page.n;
    skip += page.n;
    await yieldToEventLoop();
  }
  const sum = (i: number) => round(pages.reduce((n, p) => n + (p.ms[i] ?? 0), 0));
  return {
    aborted: false,
    paragraphs,
    pageCount: pages.length,
    finalTop: top,
    totalMs: round(performance.now() - t0),
    loadMsTotal: sum(0),
    detailMsTotal: rich ? sum(1) : null,
    pageMs: stats(pages.map((p) => p.ms.reduce((a, b) => a + b, 0))),
    payloadErrors,
    pages,
  };
}

async function bodyLevelCapture(): Promise<Record<string, unknown>> {
  return Word.run(async (context) => {
    const body = context.document.body;
    const fields = body.fields.load("items/code");
    const notes = body.footnotes.load("items/type");
    const pics = body.inlinePictures.load("items/width");
    const tcs = body.getTrackedChanges().load("items/type");
    const a = performance.now();
    await context.sync();
    const listMs = round(performance.now() - a);
    const parents = [
      ...fields.items.map((f) => f.result.paragraphs.getFirst().load("uniqueLocalId")),
      ...notes.items.map((n) => n.reference.paragraphs.getFirst().load("uniqueLocalId")),
      ...pics.items.map((p) => p.paragraph.load("uniqueLocalId")),
      ...tcs.items.map((t) => t.getRange().paragraphs.getFirst().load("uniqueLocalId")),
    ];
    const b = performance.now();
    const parentSync = await attempt(() => context.sync());
    return {
      counts: { fields: fields.items.length, footnotes: notes.items.length, inlinePictures: pics.items.length, trackedChanges: tcs.items.length },
      listMs,
      parentResolveMs: round(performance.now() - b),
      parentResolveOk: parentSync.ok,
      parentResolveError: parentSync.ok ? null : parentSync.error,
      parentsResolved: parentSync.ok ? parents.filter((p) => !!p.uniqueLocalId).length : 0,
    };
  });
}

export const perfCaptureProbe = wordProbe({
  id: "word.perf.capture",
  title: "Capture cost on a generated 3,000-paragraph document",
  group: "Word · performance",
  heavy: true,
  requires: [["WordApi", "1.6"]],
  description: "Generates 3,000 legal-ish paragraphs (lists every 10th, a field every 50th), measures rich/lean/body-level capture, then deletes them.",
  async run(ctx) {
    const data: Record<string, unknown> = {};
    return withPartialData(data, async () => {
      const rnd = mulberry32(20261204);
      const markers = await Word.run(async (context) => {
        setTracking(context, "Off");
        const start = await insertScratch(context, "perf-start marker");
        const end = await insertScratch(context, "perf-end marker");
        return { start: start.uniqueLocalId, end: end.uniqueLocalId };
      });
      const gen: Array<{ chunk: number; ms: number }> = [];
      try {
        for (let c = 0; c < TOTAL / CHUNK; c++) {
          ctx.status(`generating ${c * CHUNK}/${TOTAL}`);
          const t = performance.now();
          // Deliberate: one sync per 500-paragraph chunk.
          await Word.run(async (context) => {
            setTracking(context, "Off");
            const end = context.document.getParagraphByUniqueLocalId(markers.end);
            for (let i = c * CHUNK; i < (c + 1) * CHUNK; i++) {
              const p = end.insertParagraph(legalParagraph(i, rnd), "Before");
              if (i % 10 === 9) p.startNewList();
              if (i % 50 === 49 && has.insertField()) p.getRange("Content").insertField("End", "Date");
            }
            await context.sync();
          });
          gen.push({ chunk: c, ms: round(performance.now() - t) });
          await yieldToEventLoop();
        }
        data.generation = { paragraphs: TOTAL, chunks: gen, totalMs: round(gen.reduce((n, g) => n + g.ms, 0)) };

        ctx.status("rich capture…");
        data.rich = await capture(true);
        ctx.status("lean capture…");
        data.lean = await capture(false);
        ctx.status("body-level capture…");
        const body = await attempt(bodyLevelCapture);
        data.bodyLevel = body.ok ? body.value : { error: body.error };
      } finally {
        ctx.status("cleaning up…");
        const cleanup = await attempt(() =>
          Word.run(async (context) => {
            setTracking(context, "Off");
            const s = context.document.getParagraphByUniqueLocalId(markers.start);
            const e = context.document.getParagraphByUniqueLocalId(markers.end);
            s.getRange("Whole").expandTo(e.getRange("Whole")).delete();
            await context.sync();
          }),
        );
        data.cleanup = cleanup.ok ? { ok: true, ms: cleanup.ms } : { ok: false, error: cleanup.error, hint: "run word.fixtures.cleanup to sweep §-paragraphs" };
      }
      const rich = data.rich as { totalMs?: number; paragraphs?: number; payloadErrors?: unknown[] };
      const lean = data.lean as { totalMs?: number };
      return {
        status: "info",
        summary: `rich capture ${rich.paragraphs ?? "?"} paras in ${rich.totalMs ?? "?"} ms (${rich.payloadErrors?.length ?? 0} payload errors); lean ${lean.totalMs ?? "?"} ms`,
        data,
      };
    });
  },
});

