import { z } from "zod";

/** Output of `hashText`: 16 lowercase hex characters. */
export const TextHash = z.string().regex(/^[0-9a-f]{16}$/, "expected 16 lowercase hex characters");
export type TextHash = z.infer<typeof TextHash>;

/** `start` and `end` are UTF-16 offsets into the paragraph's served text. */
export const TextOp = z
  .object({
    start: z.number().int().min(0),
    end: z.number().int().min(0),
    insert: z.string().max(20000),
  })
  .refine((op) => op.end >= op.start, { message: "end must be ≥ start", path: ["end"] });
export type TextOp = z.infer<typeof TextOp>;

export const EditRisk = z.enum(["low", "medium", "high"]);
export type EditRisk = z.infer<typeof EditRisk>;

const ListLevel = z.number().int().min(0).max(8);

const editOpBase = {
  id: z.string(),
  runId: z.string(),
  pid: z.string(),
  baseHash: TextHash,
  ordinalHint: z.number().int().min(0),
  rationale: z.string().max(2000).optional(),
  findingId: z.string().optional(),
  risk: EditRisk,
};

function sortedAndDisjoint(ops: TextOp[]): boolean {
  for (let i = 1; i < ops.length; i++) {
    const previous = ops[i - 1];
    const current = ops[i];
    if (previous === undefined || current === undefined || current.start < previous.end) return false;
  }
  return true;
}

export const ReplaceTextEdit = z.object({
  ...editOpBase,
  kind: z.literal("replaceText"),
  ops: z
    .array(TextOp)
    .min(1)
    .refine(sortedAndDisjoint, { message: "ops must be sorted by start and must not overlap" }),
});
export type ReplaceTextEdit = z.infer<typeof ReplaceTextEdit>;

export const InsertParagraphEdit = z.object({
  ...editOpBase,
  kind: z.literal("insertParagraph"),
  position: z.enum(["before", "after"]),
  text: z.string().min(1).max(20000),
  styleFromPid: z.string().optional(),
  listLevel: ListLevel.optional(),
});
export type InsertParagraphEdit = z.infer<typeof InsertParagraphEdit>;

export const DeleteParagraphEdit = z.object({
  ...editOpBase,
  kind: z.literal("deleteParagraph"),
});
export type DeleteParagraphEdit = z.infer<typeof DeleteParagraphEdit>;

export const SetListLevelEdit = z.object({
  ...editOpBase,
  kind: z.literal("setListLevel"),
  level: ListLevel,
});
export type SetListLevelEdit = z.infer<typeof SetListLevelEdit>;

export const ApplyStyleEdit = z
  .object({
    ...editOpBase,
    kind: z.literal("applyStyle"),
    styleBuiltIn: z.string().optional(),
    style: z.string().optional(),
  })
  .refine((edit) => edit.styleBuiltIn !== undefined || edit.style !== undefined, {
    message: "styleBuiltIn or style is required",
  });
export type ApplyStyleEdit = z.infer<typeof ApplyStyleEdit>;

export const CommentEdit = z.object({
  ...editOpBase,
  kind: z.literal("comment"),
  rationale: z.string().max(2000),
  quote: z.string().min(1).max(255).optional(),
});
export type CommentEdit = z.infer<typeof CommentEdit>;

export const EditOp = z.discriminatedUnion("kind", [
  ReplaceTextEdit,
  InsertParagraphEdit,
  DeleteParagraphEdit,
  SetListLevelEdit,
  ApplyStyleEdit,
  CommentEdit,
]);
export type EditOp = z.infer<typeof EditOp>;
