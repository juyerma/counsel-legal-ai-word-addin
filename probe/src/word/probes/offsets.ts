import { applyOp, esc, textRecord, type Op } from "../../core/text";
import { createCopy, deleteParagraphs, type FixtureKey } from "../fixtures";
import { STRATEGIES } from "../strategies";
import { attempt, has, queueProtectedCounts, round, setTracking, SyncMeter, wordProbe } from "../util";

/** A semantic edit; turned into an {start,end,insert} op against whatever text it is applied to. */
export type Edit =
  | { kind: "replace"; find: string; replaceWith: string; minimal?: boolean }
  | { kind: "insertBefore"; anchor: string; insert: string }
  | { kind: "delete"; find: string };

export function opFor(text: string, e: Edit): Op | null {
  if (e.kind === "insertBefore") {
    const idx = text.indexOf(e.anchor);
    return idx < 0 ? null : { start: idx, end: idx, insert: e.insert };
  }
  const idx = text.indexOf(e.find);
  if (idx < 0) return null;
  if (e.kind === "delete") return { start: idx, end: idx + e.find.length, insert: "" };
  let start = idx;
  let end = idx + e.find.length;
  let insert = e.replaceWith;
  if (e.minimal) {
    // Trim common prefix/suffix like a backend diff would.
    while (start < end && insert.length && text[start] === insert[0]) {
      start++;
      insert = insert.slice(1);
    }
    while (end > start && insert.length && text[end - 1] === insert[insert.length - 1]) {
      end--;
      insert = insert.slice(0, -1);
    }
  }
  return { start, end, insert };
}

interface OffsetCase {
  id: string;
  fixture: FixtureKey;
  edit: Edit;
  note: string;
}

const CASES: OffsetCase[] = [
  { id: "plain.replace", fixture: "F_PLAIN", edit: { kind: "replace", find: "thirty (30)", replaceWith: "sixty (60)" }, note: "token-aligned replace" },
  {
    id: "plain.midToken",
    fixture: "F_PLAIN",
    edit: { kind: "replace", find: "Supplier", replaceWith: "Vendor", minimal: true },
    note: "minimal diff Supplie→Vendo (end boundary mid-token)",
  },
  { id: "plain.insert", fixture: "F_PLAIN", edit: { kind: "insertBefore", anchor: " within", insert: " promptly" }, note: "pure insertion" },
  { id: "plain.delete", fixture: "F_PLAIN", edit: { kind: "delete", find: " of receipt" }, note: "pure deletion" },
  { id: "field.adjacent", fixture: "F_FIELD", edit: { kind: "replace", find: "dated", replaceWith: "made" }, note: "word right before an API-inserted DATE field" },
  {
    id: "fieldOoxml.adjacent",
    fixture: "F_FIELD_OOXML",
    edit: { kind: "replace", find: "dated", replaceWith: "made" },
    note: "word right before an OOXML complex REF field",
  },
  { id: "note.adjacent", fixture: "F_NOTE", edit: { kind: "replace", find: "Fees", replaceWith: "Charges" }, note: "word carrying a footnote reference" },
  { id: "pic.adjacent", fixture: "F_PIC", edit: { kind: "replace", find: "by", replaceWith: "for" }, note: "word right before an inline picture" },
  { id: "redline.outside", fixture: "F_REDLINE", edit: { kind: "replace", find: "Payment", replaceWith: "All payment" }, note: "outside existing tracked changes" },
  { id: "hidden.adjacent", fixture: "F_HIDDEN", edit: { kind: "replace", find: " more visible", replaceWith: " additional visible" }, note: "right after hidden text" },
  {
    id: "ws.nbsp",
    fixture: "F_WS",
    edit: { kind: "replace", find: "Société\u00a0Anonyme", replaceWith: "Société Anonyme", minimal: true },
    note: "replace the NBSP itself",
  },
];

async function runCase(strategyKey: "A" | "B" | "C", c: OffsetCase): Promise<Record<string, unknown>> {
  const strategy = STRATEGIES[strategyKey];
  return Word.run(async (context) => {
    const rec: Record<string, unknown> = { strategy: strategyKey, case: c.id, fixture: c.fixture };
    setTracking(context, "Off");
    const copy = await createCopy(context, c.fixture);
    const p = copy.paragraph;
    rec.copy = copy.notes;
    try {
      p.load("text");
      const before = p.getRange().getReviewedText("Current");
      const countsBefore = queueProtectedCounts(p);
      await context.sync();
      const baseText = p.text;
      const op = opFor(baseText, c.edit);
      const editOnCurrent = opFor(before.value, c.edit);
      rec.baseText = textRecord(baseText);
      rec.currentBefore = textRecord(before.value);
      rec.op = op ? { ...op, insert: esc(op.insert), old: esc(baseText.slice(op.start, op.end)) } : null;
      if (!op || !editOnCurrent) {
        rec.ok = false;
        rec.skipped = "editTargetNotInText";
        return rec;
      }
      const expected = applyOp(before.value, editOnCurrent);
      rec.expected = textRecord(expected);

      setTracking(context, "TrackAll");
      await context.sync();
      const meter = new SyncMeter(context);
      const t0 = performance.now();
      const outcome = await attempt(() => strategy.fn(p, baseText, op, meter));
      rec.ms = round(performance.now() - t0);
      rec.syncs = meter.count;
      if (outcome.ok) {
        rec.applied = outcome.value.applied;
        rec.skipped = outcome.value.skipped;
        rec.notes = outcome.value.notes;
      } else {
        rec.applied = false;
        rec.error = outcome.error;
      }

      const after = p.getRange().getReviewedText("Current");
      p.load("text");
      const countsAfter = queueProtectedCounts(p);
      const tcs = has.trackedChanges() ? p.getTrackedChanges().load("items/type,items/text") : null;
      await context.sync();
      rec.actual = textRecord(after.value);
      rec.actualText = textRecord(p.text);
      // Word for Mac's getReviewedText("Current") can still contain a deletion we just tracked, so Paragraph.text
      // (which leaves tracked deletions out) is a second view of the same result.
      const okBy = { reviewedText: after.value === expected, paragraphText: p.text === applyOp(baseText, op) };
      rec.okBy = okBy;
      rec.ok = rec.applied === true && (okBy.reviewedText || okBy.paragraphText);
      const cb = countsBefore.read();
      const ca = countsAfter.read();
      rec.protected = { before: cb, after: ca, survived: JSON.stringify(cb) === JSON.stringify(ca) };
      rec.trackedChangesAfter = tcs ? tcs.items.map((t) => ({ type: t.type, text: esc(t.text) })) : null;
      return rec;
    } finally {
      rec.cleanupError = await deleteParagraphs(context, [p]);
    }
  });
}

export const offsetsMappingProbe = wordProbe({
  id: "word.offsets.mapping",
  title: "Map {start,end,insert} ops on baseText to minimal tracked changes (A/B/C)",
  group: "Word · edits",
  requires: [["WordApi", "1.4"]],
  description: "A = token arithmetic, B = search-based, C = Range.start/end positions (WordApiDesktop 1.4).",
  async run(ctx) {
    const results: Array<Record<string, unknown>> = [];
    for (const key of ["A", "B", "C"] as const) {
      for (const c of CASES) {
        ctx.status(`${key} · ${c.id}`);
        if (key === "C" && !has.desktop14()) {
          results.push({ strategy: key, case: c.id, ok: false, skipped: "WordApiDesktop 1.4 not supported" });
          continue;
        }
        const r = await attempt(() => runCase(key, c));
        results.push(r.ok ? r.value : { strategy: key, case: c.id, ok: false, error: r.error });
      }
    }
    const tally = (["A", "B", "C"] as const).map((k) => {
      const rows = results.filter((r) => r.strategy === k);
      const unsupported = rows.every((r) => r.skipped === "WordApiDesktop 1.4 not supported");
      return {
        strategy: k,
        unsupported,
        ok: rows.filter((r) => r.ok === true).length,
        total: rows.length,
        failed: rows.filter((r) => r.ok !== true).map((r) => String(r.case)),
      };
    });
    return {
      status: "info",
      summary: tally.map((t) => (t.unsupported ? `${t.strategy} n/a` : `${t.strategy} ${t.ok}/${t.total}`)).join(", "),
      data: { cases: CASES.map((c) => ({ id: c.id, fixture: c.fixture, note: c.note })), tally, results },
    };
  },
});
