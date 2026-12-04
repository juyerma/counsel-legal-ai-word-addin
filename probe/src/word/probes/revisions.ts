import { flatOpc, ins, para, run } from "../ooxml";
import { buildOoxml, deleteParagraphs, resolveFixtures, scratchLocation, OPPOSING } from "../fixtures";
import { textRecord } from "../../core/text";
import { setTracking, trackedChangeInfo, withPartialData, wordProbe } from "../util";

const AI_TEXT = "Counsel AI inserted this sentence via OOXML.";

export const ooxmlRevisionsProbe = wordProbe({
  id: "word.ooxml.revisions",
  title: "OOXML w:ins / w:del → real tracked changes? Author preserved?",
  group: "Word · tracked changes",
  requires: [["WordApi", "1.6"]],
  async run() {
    const data: Record<string, unknown> = {};
    return withPartialData(data, () =>
      Word.run(async (context) => {
        const { F_REDLINE: p } = await resolveFixtures(context, ["F_REDLINE"]);
        const tcs = p.getTrackedChanges().load("items/type,items/author,items/date,items/text");
        p.load("text");
        const range = p.getRange();
        const current = range.getReviewedText("Current");
        const original = range.getReviewedText("Original");
        await context.sync();
        const redlineChanges = tcs.items.map(trackedChangeInfo);
        data.redline = {
          paragraphText: textRecord(p.text),
          current: textRecord(current.value),
          original: textRecord(original.value),
          count: redlineChanges.length,
          changes: redlineChanges,
          becameTrackedChanges: redlineChanges.length > 0,
          authorPreserved: redlineChanges.length > 0 && redlineChanges.every((c) => c.authorIsOpposing),
          datePreserved: redlineChanges.length > 0 && redlineChanges.every((c) => c.date.iso === new Date(OPPOSING.date).toISOString()),
        };

        setTracking(context, "Off");
        const at = await scratchLocation(context);
        const ooxml = flatOpc(para(ins({ id: 950, author: "Counsel AI", date: new Date().toISOString().replace(/\.\d+Z$/, "Z") }, AI_TEXT)));
        const built = await buildOoxml(context, at, "F_REDLINE", ooxml, "Counsel AI inserted");
        const np = built.paragraphs[0]?.paragraph;
        if (!np) throw new Error("OOXML paragraph not found after insert");
        const ntcs = np.getTrackedChanges().load("items/type,items/author,items/date,items/text");
        np.load("text");
        await context.sync();
        const newChanges = ntcs.items.map(trackedChangeInfo);
        data.newParagraph = {
          insertNotes: built.notes,
          text: textRecord(np.text),
          count: newChanges.length,
          changes: newChanges,
          authorPreserved: newChanges.length > 0 && newChanges.every((c) => c.author === "Counsel AI"),
        };
        data.cleanupError = await deleteParagraphs(context, [np]);

        const r = data.redline as { authorPreserved: boolean; becameTrackedChanges: boolean };
        const n = data.newParagraph as { authorPreserved: boolean; count: number };
        return {
          status: r.becameTrackedChanges && r.authorPreserved && n.authorPreserved ? "pass" : "fail",
          summary: `F_REDLINE: ${redlineChanges.length} tracked change(s), author preserved ${r.authorPreserved}; new OOXML w:ins: ${n.count} change(s), author preserved ${n.authorPreserved}`,
          data,
        };
      }),
    );
  },
});
