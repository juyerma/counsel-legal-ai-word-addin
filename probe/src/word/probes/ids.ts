import { attempt, serializeError } from "../../core/errors";
import { esc, textRecord } from "../../core/text";
import { createCopy, deleteByIds, resolveFixtures, scratchLocation, TEXT } from "../fixtures";
import { setTracking, withPartialData, wordProbe } from "../util";

/** Stored in the document's add-in settings, so word.ids.reload never compares against another document's id. */
const SETTINGS_KEY = "counselProbe.ids.stability";

interface StoredId {
  pid?: string;
  text?: string;
  savedAt?: string;
}

function saveSettings(): Promise<void> {
  return new Promise((resolve, reject) => {
    Office.context.document.settings.saveAsync((r) =>
      r.status === Office.AsyncResultStatus.Succeeded ? resolve() : reject(r.error),
    );
  });
}

interface Para {
  id: string;
  text: string;
}

async function listParagraphs(context: Word.RequestContext): Promise<Para[]> {
  const ps = context.document.body.paragraphs.load("items/uniqueLocalId,items/text");
  await context.sync();
  return ps.items.map((p) => ({ id: p.uniqueLocalId, text: p.text }));
}

async function idOfFirstPlain(): Promise<string | null> {
  return Word.run(async (context) => (await listParagraphs(context)).find((p) => p.text === TEXT.F_PLAIN)?.id ?? null);
}

/** Splits `copy` after "shall" using the given raw text and reports which half kept the id. */
async function trySplit(context: Word.RequestContext, insert: string): Promise<Record<string, unknown>> {
  setTracking(context, "Off");
  const { paragraph: copy } = await createCopy(context, "F_PLAIN");
  const original = copy.uniqueLocalId;
  copy.search("shall", { matchCase: true }).getFirst().insertText(insert, "After");
  await context.sync();
  const all = await listParagraphs(context);
  const first = all.find((p) => p.text.startsWith("The Supplier shall") && p.text !== TEXT.F_PLAIN);
  const firstIdx = first ? all.indexOf(first) : -1;
  const next = firstIdx >= 0 ? all[firstIdx + 1] : undefined;
  const split = !!first && first.text === "The Supplier shall" && !!next && next.text.includes("pay all invoices");
  const kept = !split ? "n/a" : first?.id === original ? "first" : next?.id === original ? "second" : "neither";
  const cleanup = await deleteByIds(context, [original, first?.id, split ? next?.id : undefined]);
  return {
    insert: esc(insert),
    split,
    idKeptBy: kept,
    firstHalf: first ? { ...textRecord(first.text), idIsOriginal: first.id === original } : null,
    secondHalf: split && next ? { ...textRecord(next.text), idIsOriginal: next.id === original } : null,
    cleanup,
  };
}

/** Merges two adjacent paragraphs; approach 1 deletes the range spanning m1's paragraph mark. */
async function tryMerge(context: Word.RequestContext, approach: 1 | 2): Promise<Record<string, unknown>> {
  setTracking(context, "Off");
  const { paragraph: m1 } = await createCopy(context, "F_PLAIN");
  const tail = "[probe] merge tail paragraph.";
  const m2 = m1.insertParagraph(tail, "After");
  m2.load("uniqueLocalId");
  await context.sync();
  const id1 = m1.uniqueLocalId;
  const id2 = m2.uniqueLocalId;
  let how: string;
  if (approach === 1) {
    how = 'm1.getRange("End").expandTo(m2.getRange("Start")).delete()';
    m1.getRange("End").expandTo(m2.getRange("Start")).delete();
  } else {
    how = 'm1.getRange("Whole").expandTo(m2.getRange("Content")).insertText(m1+m2, "Replace")';
    m1.getRange("Whole").expandTo(m2.getRange("Content")).insertText(TEXT.F_PLAIN + tail, "Replace");
  }
  await context.sync();
  const all = await listParagraphs(context);
  const p1 = all.find((p) => p.id === id1);
  const p2 = all.find((p) => p.id === id2);
  const merged = all.find((p) => p.text.startsWith("The Supplier shall") && p.text.includes("merge tail"));
  const cleanup = await deleteByIds(context, [id1, id2, merged?.id]);
  return {
    approach: how,
    merged: !!merged,
    mergedText: merged ? textRecord(merged.text) : null,
    idKeptBy: !merged ? "n/a" : merged.id === id1 ? "first" : merged.id === id2 ? "second" : "neither",
    firstIdStillExists: !!p1,
    secondIdStillExists: !!p2,
    cleanup,
  };
}

const BASE_TEXT = "Counsel probe id base paragraph.";
const NEW_TEXT = "Counsel probe id inserted paragraph.";

type Holder = "base" | "inserted" | "other" | "none";

function holderOf(paras: Para[], id: string): Holder {
  const p = paras.find((x) => x.id === id);
  if (!p) return "none";
  return p.text === BASE_TEXT ? "base" : p.text === NEW_TEXT ? "inserted" : "other";
}

/** Inserts a paragraph next to a scratch base paragraph, deletes it again, and tracks where the base's id went. */
async function insertCase(where: "After" | "Before"): Promise<Record<string, unknown>> {
  const rec: Record<string, unknown> = { where };
  let baseId = "";
  try {
    rec.steps = await Word.run(async (context) => {
      setTracking(context, "Off");
      const at = await scratchLocation(context);
      const base = at.kind === "bodyEnd" ? context.document.body.insertParagraph(BASE_TEXT, "End") : at.paragraph.insertParagraph(BASE_TEXT, "Before");
      base.load("uniqueLocalId");
      await context.sync();
      baseId = base.uniqueLocalId;

      const inserted = base.insertParagraph(NEW_TEXT, where);
      inserted.load("uniqueLocalId");
      base.load("uniqueLocalId");
      await context.sync();
      const afterInsert = {
        baseProxyKeepsId: base.uniqueLocalId === baseId,
        insertedProxyHasBaseId: inserted.uniqueLocalId === baseId,
        idHeldBy: holderOf(await listParagraphs(context), baseId),
      };

      inserted.delete();
      await context.sync();
      const paras = await listParagraphs(context);
      const baseNow = paras.find((x) => x.text === BASE_TEXT);
      const afterDelete = { idHeldBy: holderOf(paras, baseId), baseStillThere: !!baseNow, baseIdUnchanged: baseNow?.id === baseId };
      return { afterInsert, afterDelete };
    });
    const lookup = await attempt(() =>
      Word.run(async (context) => {
        const p = context.document.getParagraphByUniqueLocalId(baseId).load("text");
        await context.sync();
        return p.text === BASE_TEXT;
      }),
    );
    rec.lookupBaseIdAfterDelete = lookup.ok ? { ok: true, isBase: lookup.value } : { ok: false, error: lookup.error };
  } catch (e) {
    rec.error = serializeError(e);
  } finally {
    rec.cleanupError = await Word.run(async (context) => {
      const doomed = (await listParagraphs(context)).filter((p) => p.text === BASE_TEXT || p.text === NEW_TEXT).map((p) => p.id);
      return (await deleteByIds(context, doomed)).error;
    }).catch((e: unknown) => serializeError(e));
  }
  return rec;
}

function describe(rec: Record<string, unknown>): string {
  const steps = rec.steps as { afterInsert: { idHeldBy: Holder }; afterDelete: { idHeldBy: Holder } } | undefined;
  if (!steps) return `${String(rec.where)}: error`;
  const lookup = rec.lookupBaseIdAfterDelete as { ok: boolean } | undefined;
  return `${String(rec.where)}: id held by ${steps.afterInsert.idHeldBy} after insert, by ${steps.afterDelete.idHeldBy} after delete; lookup ${lookup?.ok ? "ok" : "fails"}`;
}

export const idsInsertProbe = wordProbe({
  id: "word.ids.insertAfter",
  title: "Does inserting (then deleting) a neighbour paragraph move a paragraph's uniqueLocalId?",
  group: "Word · ids",
  requires: [["WordApi", "1.6"]],
  async run() {
    const after = await insertCase("After");
    const before = await insertCase("Before");
    const heldBy = (r: Record<string, unknown>) => (r.steps as { afterInsert: { idHeldBy: Holder } } | undefined)?.afterInsert.idHeldBy;
    const moved = [after, before].some((r) => heldBy(r) !== undefined && heldBy(r) !== "base");
    return {
      status: "info",
      summary: `${moved ? "ID MOVES · " : ""}${describe(after)} · ${describe(before)}`,
      data: { after, before },
    };
  },
});

export const idsStabilityProbe = wordProbe({
  id: "word.ids.stability",
  title: "uniqueLocalId across runs, edits, split and merge",
  group: "Word · ids",
  requires: [["WordApi", "1.6"]],
  async run() {
    const data: Record<string, unknown> = {};
    return withPartialData(data, async () => {
      const a = await idOfFirstPlain();
      const b = await idOfFirstPlain();
      data.acrossRuns = { found: a !== null, stable: a !== null && a === b };

      data.afterInsertText = await Word.run(async (context) => {
        setTracking(context, "Off");
        const { paragraph: copy } = await createCopy(context, "F_PLAIN");
        const before = copy.uniqueLocalId;
        copy.insertText(" [x]", "End");
        await context.sync();
        const after = (await listParagraphs(context)).find((p) => p.text === `${TEXT.F_PLAIN} [x]`);
        const cleanup = await deleteByIds(context, [before, after?.id]);
        return { found: !!after, sameId: after?.id === before, cleanup };
      });

      const split1 = await attempt(() => Word.run((context) => trySplit(context, "\n")));
      const splits: unknown[] = [split1.ok ? split1.value : { insert: "\\n", error: split1.error }];
      if (!(split1.ok && split1.value.split === true)) {
        const split2 = await attempt(() => Word.run((context) => trySplit(context, "\r")));
        splits.push(split2.ok ? split2.value : { insert: "\\r", error: split2.error });
      }
      data.split = splits;

      const merge1 = await attempt(() => Word.run((context) => tryMerge(context, 1)));
      const merges: unknown[] = [merge1.ok ? merge1.value : { approach: 1, error: merge1.error }];
      if (!(merge1.ok && merge1.value.merged === true)) {
        const merge2 = await attempt(() => Word.run((context) => tryMerge(context, 2)));
        merges.push(merge2.ok ? merge2.value : { approach: 2, error: merge2.error });
      }
      data.merge = merges;

      const pid = await Word.run(async (context) => {
        const { F_PLAIN: p } = await resolveFixtures(context, ["F_PLAIN"]);
        p.load("uniqueLocalId");
        await context.sync();
        return p.uniqueLocalId;
      });
      try {
        const record: StoredId = { pid, text: TEXT.F_PLAIN, savedAt: new Date().toISOString() };
        Office.context.document.settings.set(SETTINGS_KEY, record);
        await saveSettings();
        data.persisted = true;
      } catch (e) {
        data.persisted = serializeError(e);
      }

      const s = splits[splits.length - 1] as { split?: boolean; idKeptBy?: string };
      const m = merges[merges.length - 1] as { merged?: boolean; idKeptBy?: string };
      return {
        status: "info",
        summary: `stable across runs=${String((data.acrossRuns as { stable: boolean }).stable)}; after edit same=${String((data.afterInsertText as { sameId: boolean }).sameId)}; split→${s.split ? `id kept by ${s.idKeptBy}` : "no split"}; merge→${m.merged ? `id kept by ${m.idKeptBy}` : "no merge"}`,
        data,
      };
    });
  },
});

export const idsReloadProbe = wordProbe({
  id: "word.ids.reload",
  title: "uniqueLocalId after task-pane reload / document reopen",
  group: "Word · ids",
  requires: [["WordApi", "1.6"]],
  interactive: {
    instructions:
      "Run word.ids.stability in THIS document first. Close and reopen the task pane (or save, close and reopen the document), open the probe again and run this probe.",
  },
  async run() {
    let stored: StoredId | null = null;
    try {
      stored = (Office.context.document.settings.get(SETTINGS_KEY) as StoredId | null) ?? null;
    } catch {
      stored = null;
    }
    if (!stored?.pid || !stored.text) {
      return {
        status: "skip",
        summary: "No id stored in this document — run word.ids.stability here first (and save the document before reopening it)",
        data: { storage: "documentSettings" },
      };
    }
    const text = stored.text;
    const candidates = await Word.run(async (context) => (await listParagraphs(context)).filter((p) => p.text === text));
    const same = candidates.some((c) => c.id === stored?.pid);
    const ageSec = stored.savedAt ? Math.round((Date.now() - Date.parse(stored.savedAt)) / 1000) : null;
    return {
      status: candidates.length ? (same ? "pass" : "fail") : "skip",
      summary: candidates.length ? `id ${same ? "SURVIVED" : "CHANGED"} (stored ${ageSec ?? "?"} s ago)` : "paragraph with stored text not found",
      data: { sameId: same, candidates: candidates.length, savedAt: stored.savedAt, ageSec, storage: "documentSettings" },
    };
  },
});
