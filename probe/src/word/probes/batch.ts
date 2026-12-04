import { serializeError } from "../../core/errors";
import { textRecord } from "../../core/text";
import { createCopy, deleteParagraphs } from "../fixtures";
import { setTracking, withPartialData, wordProbe } from "../util";

export const batchPartialFailureProbe = wordProbe({
  id: "word.batch.partialFailure",
  title: "Does a failed sync partially apply earlier queued writes?",
  group: "Word · batching",
  requires: [["WordApi", "1.6"]],
  async run() {
    const data: Record<string, unknown> = {};
    return withPartialData(data, async () => {
      const copyId = await Word.run(async (context) => {
        setTracking(context, "Off");
        const { paragraph } = await createCopy(context, "F_PLAIN");
        data.orNullObjectOnDocument = typeof (context.document as unknown as Record<string, unknown>).getParagraphByUniqueLocalIdOrNullObject === "function";
        data.orNullObjectOnPrototype =
          typeof Word !== "undefined" &&
          typeof (Word.Document?.prototype as unknown as Record<string, unknown> | undefined)?.getParagraphByUniqueLocalIdOrNullObject === "function";
        return paragraph.uniqueLocalId;
      });

      await Word.run(async (context) => {
        const copy = context.document.getParagraphByUniqueLocalId(copyId);
        copy.insertText(" [A]", "End");
        context.document.getParagraphByUniqueLocalId("00000000-0000-0000-0000-000000000000").load("text");
        try {
          await context.sync();
          data.syncError = null;
        } catch (e) {
          data.syncError = serializeError(e);
        }
      });

      return Word.run(async (context) => {
        const copy = context.document.getParagraphByUniqueLocalId(copyId);
        copy.load("text");
        await context.sync();
        const partialApplied = copy.text.endsWith(" [A]");
        data.copyTextAfter = textRecord(copy.text);
        data.partialApplied = partialApplied;
        data.cleanupError = await deleteParagraphs(context, [copy]);
        const err = data.syncError as { code?: unknown } | null;
        return {
          status: "info",
          summary: `failed sync (${String(err?.code ?? "no error!")}) — earlier write ${partialApplied ? "WAS applied" : "was NOT applied"}; OrNullObject exists: ${String(data.orNullObjectOnDocument)}`,
          data,
        };
      });
    });
  },
});
