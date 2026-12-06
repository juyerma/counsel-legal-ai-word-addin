import { z } from "zod";

export const SnapshotParagraph = z.object({
  pid: z.string().min(1).max(200),
  ordinal: z.number().int().min(0),
  text: z.string().max(100_000),
  style: z.string().max(200).optional(),
  headingLevel: z.number().int().min(1).max(9).optional(),
  listString: z.string().max(50).optional(),
  listLevel: z.number().int().min(0).max(8).optional(),
  inTable: z.boolean(),
  flags: z.object({ trackedChanges: z.boolean(), lockedControl: z.boolean() }),
});
export type SnapshotParagraph = z.infer<typeof SnapshotParagraph>;

export const WordSnapshot = z.object({
  kind: z.literal("word"),
  paragraphs: z.array(SnapshotParagraph).max(20_000),
  selectedPids: z.array(z.string()),
});
export type WordSnapshot = z.infer<typeof WordSnapshot>;
