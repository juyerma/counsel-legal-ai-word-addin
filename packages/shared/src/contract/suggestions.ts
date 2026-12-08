import { z } from "zod";
import { EditRisk, TextOp } from "./edits";

export const RiskTag = z.enum(["amount", "date", "deletion", "contact"]);
export type RiskTag = z.infer<typeof RiskTag>;

/**
 * `baseText` is the target paragraph's text as Counsel read it, and `quote` an excerpt of it. An edit's `ops` apply
 * to `baseText`; a flag has no ops. A paragraph suggestion has no ops either: `insertParagraph` adds `paragraph.text`
 * before or after its target (the anchor), and `deleteParagraph` deletes its target.
 */
export const Suggestion = z
  .object({
    id: z.string(),
    runId: z.string(),
    kind: z.enum(["edit", "flag", "insertParagraph", "deleteParagraph"]),
    title: z.string().min(1).max(200),
    rationale: z.string().max(2000).optional(),
    risk: EditRisk,
    riskTags: z.array(RiskTag),
    pid: z.string(),
    ordinal: z.number().int().min(0),
    quote: z.string().min(1).max(2000),
    baseText: z.string().max(100_000),
    ops: z.array(TextOp),
    paragraph: z.object({ position: z.enum(["before", "after"]), text: z.string().min(1).max(20000) }).optional(),
    sourceQuote: z.object({ docId: z.string(), title: z.string(), quote: z.string().max(2000) }).optional(),
  })
  .superRefine((suggestion, ctx) => {
    const { kind, ops, baseText, quote, paragraph } = suggestion;
    if (kind === "edit" && ops.length === 0) {
      ctx.addIssue({ code: "custom", message: "an edit needs at least one op", path: ["ops"] });
    }
    if (kind !== "edit" && ops.length > 0) {
      ctx.addIssue({ code: "custom", message: `${kind} suggestions have no ops`, path: ["ops"] });
    }
    if (kind === "insertParagraph" && paragraph === undefined) {
      ctx.addIssue({ code: "custom", message: "insertParagraph suggestions need paragraph", path: ["paragraph"] });
    }
    if (kind !== "insertParagraph" && paragraph !== undefined) {
      ctx.addIssue({ code: "custom", message: `${kind} suggestions have no paragraph`, path: ["paragraph"] });
    }
    let previousEnd = 0;
    for (const [index, op] of ops.entries()) {
      if (op.start < previousEnd) {
        ctx.addIssue({
          code: "custom",
          message: "ops must be sorted by start and must not overlap",
          path: ["ops", index],
        });
      }
      if (op.end > baseText.length) {
        ctx.addIssue({ code: "custom", message: "op must lie within baseText", path: ["ops", index, "end"] });
      }
      previousEnd = op.end;
    }
    if (!baseText.includes(quote)) {
      ctx.addIssue({ code: "custom", message: "quote must be a substring of baseText", path: ["quote"] });
    }
  });
export type Suggestion = z.infer<typeof Suggestion>;

/** A tracked change Counsel made, matched by type and text when the run is rejected. */
export const ChangeFingerprint = z.object({ type: z.enum(["Added", "Deleted"]), text: z.string() });
export type ChangeFingerprint = z.infer<typeof ChangeFingerprint>;

/**
 * What an apply wrote to one paragraph: `preText` is the live text before writing and `postText` the canonical
 * text read back afterwards. `keyCounts` holds, for each fingerprint's key (`fingerprintKey` in the gateway), how
 * many tracked changes with that key the paragraph held right after the apply, so Reject this run can tell when one
 * of them may be someone else's. For `insertParagraph`, `pid` is the new paragraph and `preText` is `""`; for
 * `deleteParagraph`, `postText` is `""`.
 */
export const AppliedRecord = z.object({
  kind: z.enum(["text", "insertParagraph", "deleteParagraph"]),
  suggestionId: z.string(),
  pid: z.string(),
  fingerprints: z.array(ChangeFingerprint),
  commentIds: z.array(z.string()),
  preText: z.string(),
  postText: z.string(),
  keyCounts: z.record(z.string(), z.number().int().min(0)),
});
export type AppliedRecord = z.infer<typeof AppliedRecord>;

export const SuggestionStatus = z.enum([
  "pending",
  "applying",
  "applied",
  "discarded",
  "conflict",
  "failed",
  "blocked",
  "rejected",
]);
export type SuggestionStatus = z.infer<typeof SuggestionStatus>;

/** A status a saved thread holds: `applying` lasts only while the pane writes, so it is never stored. */
export const SavedSuggestionStatus = SuggestionStatus.exclude(["applying"]);
export type SavedSuggestionStatus = z.infer<typeof SavedSuggestionStatus>;
