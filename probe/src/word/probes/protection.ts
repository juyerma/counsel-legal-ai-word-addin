import { attempt, serializeError } from "../../core/errors";

/** Queues all searches in one batch; if the batch fails, isolates each needle (deliberate per-needle syncs). */
async function searchCounts(context: Word.RequestContext, p: Word.Paragraph, needles: string[]): Promise<unknown[]> {
  const queued = needles.map((n) => p.search(n, { matchCase: true }).load("items/text"));
  try {
    await context.sync();
    return queued.map((q) => ({ count: q.items.length }));
  } catch (batchError) {
    const out: unknown[] = [];
    for (const n of needles) {
      const r = p.search(n, { matchCase: true }).load("items/text");
      try {
        await context.sync();
        out.push({ count: r.items.length, isolated: true });
      } catch (e) {
        out.push({ error: serializeError(e), isolated: true });
      }
    }
    return out.map((o) => ({ ...(o as object), batchError: serializeError(batchError).code }));
  }
}
import { textRecord } from "../../core/text";
import { escapeSearch } from "../strategies";
import { deleteParagraphs, insertScratch, resolveFixtures, TEXT } from "../fixtures";
import { setTracking, withPartialData, wordProbe } from "../util";

export const contentControlsLockedProbe = wordProbe({
  id: "word.contentControls.locked",
  title: "Locked content control: detection and write attempt",
  group: "Word · protection",
  requires: [["WordApi", "1.3"]],
  async run() {
    const data: Record<string, unknown> = {};
    return withPartialData(data, async () => {
      await Word.run(async (context) => {
        const { F_CC_LOCKED: p } = await resolveFixtures(context, ["F_CC_LOCKED"]);
        const parent = p.parentContentControlOrNullObject;
        parent.load("id,cannotEdit,tag");
        const own = p.contentControls.load("items/id");
        p.load("text");
        await context.sync();
        data.parentContentControl = {
          isNullObject: parent.isNullObject,
          cannotEdit: parent.isNullObject ? null : parent.cannotEdit,
          tagMatches: parent.isNullObject ? null : parent.tag === "probe-locked",
        };
        data.paragraphContentControlsCount = own.items.length;
        data.textBefore = textRecord(p.text);
      });
      const write = await attempt(() =>
        Word.run(async (context) => {
          const { F_CC_LOCKED: p } = await resolveFixtures(context, ["F_CC_LOCKED"]);
          setTracking(context, "Off");
          p.insertText(" x", "End");
          await context.sync();
        }),
      );
      data.write = write.ok ? { succeeded: true } : { succeeded: false, error: write.error };
      if (write.ok) {
        // Unexpected success: restore the fixture text.
        data.restore = await attempt(() =>
          Word.run(async (context) => {
            const { F_CC_LOCKED: p } = await resolveFixtures(context, ["F_CC_LOCKED"]);
            const cc = p.parentContentControlOrNullObject;
            cc.load("cannotEdit");
            await context.sync();
            if (!cc.isNullObject) cc.cannotEdit = false;
            p.insertText(TEXT.F_CC_LOCKED, "Replace");
            if (!cc.isNullObject) cc.cannotEdit = true;
            await context.sync();
          }),
        );
      }
      const pc = data.parentContentControl as { isNullObject: boolean; cannotEdit: boolean | null };
      const code = write.ok ? "write succeeded" : String(write.error.code ?? write.error.name);
      return {
        status: !pc.isNullObject && pc.cannotEdit === true && !write.ok ? "pass" : "fail",
        summary: `parentCC null=${pc.isNullObject} cannotEdit=${String(pc.cannotEdit)}; paragraph.contentControls=${String(data.paragraphContentControlsCount)}; write → ${code}`,
        data,
      };
    });
  },
});

const SPECIALS: Array<[label: string, needle: string]> = [
  ["caret ^", "^"],
  ["caret escaped ^^", "^^"],
  ["question ?", "?"],
  ["star *", "*"],
  ["paren (", "("],
  ["nbsp U+00A0", "\u00a0"],
  ["nbsp code ^s", "^s"],
  ["tab U+0009", "\t"],
  ["tab code ^t", "^t"],
];

export const searchLimitsProbe = wordProbe({
  id: "word.search.limits",
  title: "Search limits: 255 chars, special characters, hidden & deleted text",
  group: "Word · search",
  requires: [["WordApi", "1.3"]],
  async run() {
    const data: Record<string, unknown> = {};
    return withPartialData(data, () =>
      Word.run(async (context) => {
        const { F_PLAIN, F_HIDDEN, F_REDLINE } = await resolveFixtures(context, ["F_PLAIN", "F_HIDDEN", "F_REDLINE"]);
        const len = async (p: Word.Paragraph, needle: string) =>
          attempt(async () => {
            const r = p.search(needle, { matchCase: true }).load("items/text");
            await context.sync();
            return r.items.length;
          });
        data.len255 = await len(F_PLAIN, "x".repeat(255));
        data.len256 = await len(F_PLAIN, "x".repeat(256));

        setTracking(context, "Off");
        const scratch = await insertScratch(context, "Caret ^ question ? star * paren ( nbsp\u00a0here tab\there.");
        try {
          const counts = await searchCounts(context, scratch, SPECIALS.map(([, n]) => n));
          data.specials = Object.fromEntries(SPECIALS.map(([label], i) => [label, counts[i]]));
          data.scratchText = textRecord(scratch.text);
        } finally {
          data.cleanupError = await deleteParagraphs(context, [scratch]);
        }
        const hidden = await len(F_HIDDEN, TEXT.F_HIDDEN_HIDDEN);
        const deleted = await len(F_REDLINE, TEXT.F_REDLINE_DEL);
        const inserted = await len(F_REDLINE, TEXT.F_REDLINE_INS);
        data.hiddenTextFound = hidden.ok ? hidden.value : hidden.error;
        data.deletedTextFound = deleted.ok ? deleted.value : deleted.error;
        data.insertedTextFound = inserted.ok ? inserted.value : inserted.error;
        data.escapeSearchExample = escapeSearch("a^b");
        const l256 = data.len256 as { ok: boolean; error?: { code?: unknown } };
        return {
          status: "info",
          summary: `256 chars → ${l256.ok ? "no error" : String(l256.error?.code)}; hidden found=${JSON.stringify(data.hiddenTextFound)}; deleted found=${JSON.stringify(data.deletedTextFound)}`,
          data,
        };
      }),
    );
  },
});
