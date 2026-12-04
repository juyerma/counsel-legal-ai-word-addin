import { attempt, round, serializeError } from "../../core/errors";
import { asyncCall } from "../../core/office";
import { stats } from "../../core/text";
import { createCopy, deleteByIds, fixtureId, resolveFixtures } from "../fixtures";
import { setTracking, withPartialData, wordProbe } from "../util";

interface EvtRecord {
  eventType: string;
  source: string;
  ids: string[];
  t: number;
}

type ParagraphEventArgs = Word.ParagraphAddedEventArgs | Word.ParagraphChangedEventArgs | Word.ParagraphDeletedEventArgs;

interface Removable {
  remove(): void;
  context: OfficeExtension.ClientRequestContext;
}

/** Registers onParagraphChanged/Added/Deleted (WordApi 1.6) and funnels events into sink. */
async function registerParagraphEvents(sink: (e: EvtRecord) => void): Promise<Removable[]> {
  return Word.run(async (context) => {
    const handler = async (args: ParagraphEventArgs) => {
      sink({ eventType: args.type, source: args.source, ids: args.uniqueLocalIds ?? [], t: performance.now() });
    };
    const results: Removable[] = [
      context.document.onParagraphChanged.add(handler),
      context.document.onParagraphAdded.add(handler),
      context.document.onParagraphDeleted.add(handler),
    ];
    await context.sync();
    return results;
  });
}

/**
 * The documented removal pattern is Word.run(handlerResult.context, …), but the typings have no
 * Word.run overload taking a RequestContext — hence the cast. Falls back to remove() + sync().
 */
type RunWithContext = (ctx: OfficeExtension.ClientRequestContext, batch: (c: OfficeExtension.ClientRequestContext) => Promise<void>) => Promise<void>;

async function removeHandlers(results: Removable[]): Promise<{ path: string; error: unknown }> {
  const first = results[0];
  if (!first) return { path: "none", error: null };
  try {
    await (Word.run as unknown as RunWithContext)(first.context, async (c) => {
      for (const r of results) r.remove();
      await c.sync();
    });
    return { path: "Word.run(handlerResult.context)", error: null };
  } catch (e) {
    try {
      for (const r of results) r.remove();
      await first.context.sync();
      return { path: "remove()+context.sync()", error: serializeError(e) };
    } catch (e2) {
      return { path: "failed", error: [serializeError(e), serializeError(e2)] };
    }
  }
}

export const eventsApiWritesProbe = wordProbe({
  id: "word.events.apiWrites",
  title: "Paragraph events fired by our own API writes (incl. tracked deletion)",
  group: "Word · events",
  requires: [["WordApi", "1.6"]],
  async run(ctx) {
    const data: Record<string, unknown> = {};
    return withPartialData(data, async () => {
      const ids = await Word.run(async (context) => {
        setTracking(context, "Off");
        const a = await createCopy(context, "F_PLAIN");
        const b = await createCopy(context, "F_PLAIN");
        const c = await createCopy(context, "F_PLAIN");
        return { A: a.paragraph.uniqueLocalId, B: b.paragraph.uniqueLocalId, C: c.paragraph.uniqueLocalId, N: "" };
      });
      const label = (id: string) =>
        id === ids.A ? "copyA" : id === ids.B ? "copyB" : id === ids.C ? "copyC" : id === ids.N ? "inserted" : id === fixtureId("F_PLAIN") ? "fixture:F_PLAIN" : "other";

      const events: EvtRecord[] = [];
      const handlers = await registerParagraphEvents((e) => events.push(e));
      await ctx.wait(800, "settling");
      events.length = 0;

      const actions: Array<Record<string, unknown>> = [];
      const act = async (name: string, expected: () => string, fn: (context: Word.RequestContext) => Promise<void>) => {
        ctx.status(name);
        const tStart = performance.now();
        const r = await attempt(() => Word.run(fn));
        const tAction = performance.now();
        await ctx.wait(3000, `${name}: collecting events`);
        const got = events.filter((e) => e.t >= tStart);
        events.length = 0;
        actions.push({
          action: name,
          ok: r.ok,
          error: r.ok ? undefined : r.error,
          expected: label(expected()),
          events: got.map((e) => ({
            eventType: e.eventType,
            source: e.source,
            ids: e.ids.map(label),
            matchesExpected: e.ids.includes(expected()),
            msAfterAction: round(e.t - tAction),
          })),
        });
      };

      try {
        await act("insertText", () => ids.A, async (context) => {
          context.document.getParagraphByUniqueLocalId(ids.A).insertText(" [evt]", "End");
          await context.sync();
        });
        await act("insertParagraph", () => ids.N, async (context) => {
          const np = context.document.getParagraphByUniqueLocalId(ids.A).insertParagraph("[probe] Inserted by probe (event test).", "After");
          np.load("uniqueLocalId");
          await context.sync();
          ids.N = np.uniqueLocalId;
        });
        await act("deleteParagraph", () => ids.B, async (context) => {
          context.document.getParagraphByUniqueLocalId(ids.B).delete();
          await context.sync();
        });
        await act("trackedDeleteParagraph", () => ids.C, async (context) => {
          setTracking(context, "TrackAll");
          context.document.getParagraphByUniqueLocalId(ids.C).delete();
          await context.sync();
          setTracking(context, "Off");
          await context.sync();
        });
      } finally {
        data.removeHandlers = await removeHandlers(handlers);
        data.cleanup = await Word.run((context) => deleteByIds(context, [ids.A, ids.B, ids.C, ids.N]));
      }
      data.actions = actions;
      const fired = (name: string, type?: string) => {
        const a = actions.find((x) => x.action === name) as { events?: Array<{ eventType: string; matchesExpected: boolean }> } | undefined;
        return (a?.events ?? []).filter((e) => (!type || e.eventType === type) && e.matchesExpected).length > 0;
      };
      const tracked = actions.find((x) => x.action === "trackedDeleteParagraph") as { events?: Array<{ eventType: string }> } | undefined;
      data.trackedDeletionEventTypes = [...new Set((tracked?.events ?? []).map((e) => e.eventType))];
      data.trackedDeletionFiresDeleted = (tracked?.events ?? []).some((e) => e.eventType === "ParagraphDeleted");
      data.summary = {
        changedOnInsertText: fired("insertText", "ParagraphChanged"),
        addedOnInsertParagraph: fired("insertParagraph", "ParagraphAdded"),
        deletedOnDelete: fired("deleteParagraph", "ParagraphDeleted"),
        deletedOnTrackedDelete: data.trackedDeletionFiresDeleted,
      };
      const s = data.summary as Record<string, unknown>;
      return {
        status: "info",
        summary: `changed:${String(s.changedOnInsertText)} added:${String(s.addedOnInsertParagraph)} deleted:${String(s.deletedOnDelete)} trackedDelete→[${(data.trackedDeletionEventTypes as string[]).join(",") || "none"}]`,
        data,
      };
    });
  },
});

export const eventsTypingProbe = wordProbe({
  id: "word.events.typing",
  title: "Event cadence while the user types",
  group: "Word · events",
  requires: [["WordApi", "1.6"]],
  interactive: {
    instructions:
      "Click Start, then click into the paragraph that says TYPE HERE and type continuously for about 5 seconds. Collection runs for 10 seconds.",
  },
  async run(ctx) {
    const data: Record<string, unknown> = {};
    return withPartialData(data, async () => {
      const typeId = await Word.run(async (context) => {
        const { F_TYPE: p } = await resolveFixtures(context, ["F_TYPE"]);
        p.load("uniqueLocalId");
        await context.sync();
        return p.uniqueLocalId;
      });
      const events: EvtRecord[] = [];
      const t0 = performance.now();
      const handlers = await registerParagraphEvents((e) => events.push(e));
      const selectionHandler = () => events.push({ eventType: "DocumentSelectionChanged", source: "Office.js common", ids: [], t: performance.now() });
      const sel = await attempt(() =>
        asyncCall<void>((cb) => Office.context.document.addHandlerAsync(Office.EventType.DocumentSelectionChanged, selectionHandler, cb)),
      );
      data.selectionHandlerAdded = sel.ok ? true : sel.error;
      try {
        await ctx.wait(10_000, "Type in the TYPE HERE paragraph");
      } finally {
        data.removeHandlers = await removeHandlers(handlers);
        if (sel.ok) {
          const rm = await attempt(() =>
            asyncCall<void>((cb) =>
              Office.context.document.removeHandlerAsync(Office.EventType.DocumentSelectionChanged, { handler: selectionHandler }, cb),
            ),
          );
          data.selectionHandlerRemoved = rm.ok ? true : rm.error;
        }
      }
      const byType = new Map<string, EvtRecord[]>();
      for (const e of events) byType.set(e.eventType, [...(byType.get(e.eventType) ?? []), e]);
      const perType: Record<string, unknown> = {};
      for (const [type, list] of byType) {
        const gaps = list.slice(1).map((e, i) => e.t - (list[i]?.t ?? e.t));
        perType[type] = {
          count: list.length,
          firstAtMs: round((list[0]?.t ?? t0) - t0),
          interArrivalMs: stats(gaps),
          idsMatchFType: list.filter((e) => e.ids.includes(typeId)).length,
          idsOther: list.filter((e) => e.ids.length > 0 && !e.ids.includes(typeId)).length,
          sources: [...new Set(list.map((e) => e.source))],
        };
      }
      data.perType = perType;
      data.totalEvents = events.length;
      const changed = perType.ParagraphChanged as { count: number; interArrivalMs: { p50: number } | null } | undefined;
      return {
        status: events.length ? "info" : "fail",
        summary: changed
          ? `ParagraphChanged ×${changed.count}, median gap ${changed.interArrivalMs?.p50 ?? "-"} ms; total ${events.length} events`
          : `no ParagraphChanged events (${events.length} events total)`,
        data,
      };
    });
  },
});
