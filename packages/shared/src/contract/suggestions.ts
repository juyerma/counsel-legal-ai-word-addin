import { z } from "zod";
import { EditRisk, TextOp } from "./edits";

export const RiskTag = z.enum(["amount", "date", "deletion"]);
export type RiskTag = z.infer<typeof RiskTag>;

/** `ops` apply to `baseText`, the target paragraph's text as Counsel read it. A flag has no ops. */
export const Suggestion = z
  .object({
    id: z.string(),
    runId: z.string(),
    kind: z.enum(["edit", "flag"]),
    title: z.string().min(1).max(200),
    rationale: z.string().max(2000).optional(),
    risk: EditRisk,
    riskTags: z.array(RiskTag),
    pid: z.string(),
    ordinal: z.number().int().min(0),
    quote: z.string().min(1).max(2000),
    baseText: z.string().max(100_000),
    ops: z.array(TextOp),
    sourceQuote: z.object({ docId: z.string(), title: z.string(), quote: z.string().max(2000) }).optional(),
  })
  .superRefine((suggestion, ctx) => {
    const { kind, ops, baseText, quote } = suggestion;
    if (kind === "edit" && ops.length === 0) {
      ctx.addIssue({ code: "custom", message: "an edit needs at least one op", path: ["ops"] });
    }
    if (kind === "flag" && ops.length > 0) {
      ctx.addIssue({ code: "custom", message: "a flag has no ops", path: ["ops"] });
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
