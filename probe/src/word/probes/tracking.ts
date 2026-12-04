import { esc, textRecord } from "../../core/text";
import { createCopy, deleteParagraphs } from "../fixtures";
import { searchStrategy } from "../strategies";
import { opFor, type Edit } from "./offsets";
import {
  attempt,
  dateInfo,
  readTrackingMode,
  safeAuthor,
  setTracking,
  SyncMeter,
  withPartialData,
  wordProbe,
  type TrackingMode,
} from "../util";

async function trackThenRestore(mode: TrackingMode, restoreTo: TrackingMode): Promise<Record<string, unknown>> {
  return Word.run(async (context) => {
    setTracking(context, "Off");
    const { paragraph: copy } = await createCopy(context, "F_PLAIN");
    try {
      // The step under test: switch on, write, switch back — one batch, one sync.
      context.document.changeTrackingMode = mode;
      copy.insertText(" [tracked?]", "End");
      context.document.changeTrackingMode = restoreTo;
      const syncAt = Date.now();
      await context.sync();

      const tcs = copy.getTrackedChanges().load("items/type,items/author,items/date,items/text");
      context.document.load("changeTrackingMode");
      await context.sync();
      const changes = tcs.items.map((t) => ({
        type: t.type,
        text: esc(t.text),
        author: safeAuthor(t.author),
        authorNonEmpty: t.author !== "",
        authorIsOpposing: t.author === "Opposing Counsel",
        authorIsUnknown: t.author === "Unknown",
        authorLength: t.author.length,
        date: dateInfo(t.date),
        dateSkewFromSyncMs: dateInfo(t.date).iso ? new Date(t.date).getTime() - syncAt : null,
      }));
      return {
        mode,
        restoreTo,
        finalMode: context.document.changeTrackingMode,
        finalModeIsRestoreTo: context.document.changeTrackingMode === restoreTo,
        writeTracked: changes.some((c) => c.type === "Added"),
        count: changes.length,
        changes,
      };
    } finally {
      await deleteParagraphs(context, [copy]);
    }
  });
}

export const trackingModesProbe = wordProbe({
  id: "word.tracking.modes",
  title: "changeTrackingMode: set TrackAll → write → restore in one batch",
  group: "Word · tracked changes",
  requires: [
    ["WordApi", "1.4"],
    ["WordApi", "1.6"],
  ],
  async run(ctx) {
    const data: Record<string, unknown> = {};
    return withPartialData(data, async () => {
      const original = (await readTrackingMode()) ?? "Off";
      data.originalMode = original;
      const variants: Array<[TrackingMode, TrackingMode]> = [
        ["TrackAll", original],
        ["TrackMineOnly", original],
      ];
      if (original !== "Off") variants.push(["TrackAll", "Off"], ["TrackMineOnly", "Off"]);
      const runs: unknown[] = [];
      for (const [mode, restoreTo] of variants) {
        ctx.status(`${mode} → ${restoreTo}`);
        const r = await attempt(() => trackThenRestore(mode, restoreTo));
        runs.push(r.ok ? r.value : { mode, restoreTo, error: r.error });
      }
      data.runs = runs;
      const ok = runs as Array<{ mode?: string; writeTracked?: boolean; finalModeIsRestoreTo?: boolean }>;
      const trackAll = ok.find((r) => r.mode === "TrackAll");
      const mine = ok.find((r) => r.mode === "TrackMineOnly");
      return {
        status: trackAll?.writeTracked && mine?.writeTracked ? "pass" : "fail",
        summary: `TrackAll write tracked=${String(trackAll?.writeTracked)} (mode restored=${String(trackAll?.finalModeIsRestoreTo)}); TrackMineOnly tracked=${String(mine?.writeTracked)}`,
        data,
      };
    });
  },
});

interface Fp {
  type: string;
  text: string;
  authorIsOpposing: boolean;
}

const fpKey = (f: Fp) => `${f.type}|${f.text}`;

export const fingerprintRejectProbe = wordProbe({
  id: "word.tracking.fingerprintReject",
  title: "Reject only our own tracked changes by {type,text} fingerprint",
  group: "Word · tracked changes",
  requires: [["WordApi", "1.6"]],
  async run() {
    const data: Record<string, unknown> = {};
    return withPartialData(data, () =>
      Word.run(async (context) => {
        setTracking(context, "Off");
        const { paragraph: copy } = await createCopy(context, "F_REDLINE");
        try {
          const beforeList = copy.getTrackedChanges().load("items/type,items/text,items/author");
          copy.load("text");
          const curBefore = copy.getRange().getReviewedText("Current");
          await context.sync();
          const before: Fp[] = beforeList.items.map((t) => ({ type: t.type, text: t.text, authorIsOpposing: t.author === "Opposing Counsel" }));
          const baseText = copy.text;
          data.before = { current: textRecord(curBefore.value), changes: before.map((f) => ({ ...f, text: esc(f.text) })) };

          setTracking(context, "TrackAll");
          await context.sync();
          const edits: Edit[] = [
            { kind: "replace", find: "Payment", replaceWith: "All payment" },
            { kind: "replace", find: "days", replaceWith: "business days" },
          ];
          // Apply ops right-to-left against the same baseText, as the product would.
          const ops = edits.map((e) => opFor(baseText, e)).filter((o): o is NonNullable<typeof o> => o !== null);
          ops.sort((a, b) => b.start - a.start);
          const meter = new SyncMeter(context);
          const applied: unknown[] = [];
          for (const op of ops) applied.push(await searchStrategy(copy, baseText, op, meter));
          data.edits = { ops: ops.map((o) => ({ ...o, insert: esc(o.insert) })), applied, syncs: meter.count };

          const afterList = copy.getTrackedChanges().load("items/type,items/text,items/author");
          const curEdited = copy.getRange().getReviewedText("Current");
          await context.sync();
          const pool = new Map<string, number>();
          for (const f of before) pool.set(fpKey(f), (pool.get(fpKey(f)) ?? 0) + 1);
          const ours: Word.TrackedChange[] = [];
          const afterFps = afterList.items.map((t) => {
            const f: Fp = { type: t.type, text: t.text, authorIsOpposing: t.author === "Opposing Counsel" };
            const left = pool.get(fpKey(f)) ?? 0;
            const isNew = left === 0;
            if (isNew) ours.push(t);
            else pool.set(fpKey(f), left - 1);
            return { ...f, text: esc(f.text), isNew, author: safeAuthor(t.author) };
          });
          data.afterEdit = { current: textRecord(curEdited.value), changes: afterFps, newCount: ours.length };

          for (const t of ours) t.reject();
          await context.sync();

          const finalList = copy.getTrackedChanges().load("items/type,items/text,items/author");
          const curFinal = copy.getRange().getReviewedText("Current");
          await context.sync();
          const final: Fp[] = finalList.items.map((t) => ({ type: t.type, text: t.text, authorIsOpposing: t.author === "Opposing Counsel" }));
          const sortKeys = (l: Fp[]) => l.map((f) => `${fpKey(f)}|${f.authorIsOpposing}`).sort();
          const textRestored = curFinal.value === curBefore.value;
          const opposingIntact = JSON.stringify(sortKeys(final)) === JSON.stringify(sortKeys(before));
          data.final = { current: textRecord(curFinal.value), changes: final.map((f) => ({ ...f, text: esc(f.text) })), textRestored, opposingIntact };
          return {
            status: textRestored && opposingIntact ? "pass" : "fail",
            summary: `${ours.length} own change(s) fingerprinted & rejected; text restored=${textRestored}; opposing changes intact=${opposingIntact}`,
            data,
          };
        } finally {
          data.cleanupError = await deleteParagraphs(context, [copy]);
        }
      }),
    );
  },
});
