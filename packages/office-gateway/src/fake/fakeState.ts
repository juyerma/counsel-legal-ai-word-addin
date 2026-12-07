import { ChangeFingerprint } from "@counsel/shared";
import { z } from "zod";
import type { FakeComment, FakeParagraph, FakeState } from "./fakeWordDocument";

/** A schema for every field of `T`, optional ones included: a field added to `T` without one here is a type error. */
type ShapeOf<T> = { [K in keyof T]-?: z.ZodType<T[K]> };

const count = z.number().int().min(0);

const FakeParagraphSchema = z.object({
  pid: z.string(),
  text: z.string(),
  styleBuiltIn: z.string().optional(),
  listLevel: z.number().int().optional(),
  listString: z.string().optional(),
  tableNesting: z.number().int().optional(),
  trackedChanges: z.boolean().optional(),
  lockedControl: z.boolean().optional(),
} satisfies ShapeOf<FakeParagraph>);

const FakeCommentSchema = z.object({
  id: z.string(),
  text: z.string(),
  replies: z.array(z.string()).optional(),
} satisfies ShapeOf<FakeComment>);

const FakeStateSchema = z.object({
  paragraphs: z.array(FakeParagraphSchema),
  changes: z.array(z.tuple([z.string(), z.array(ChangeFingerprint)])),
  comments: z.array(z.tuple([z.string(), z.array(FakeCommentSchema)])),
  commentCount: count,
  renumbers: count,
  inserts: count,
  settings: z.record(z.string(), z.string()),
} satisfies ShapeOf<FakeState>);

/** `value` as a saved fake document (`FakeWordDocument.state()`), or undefined when it isn't one. */
export function parseFakeState(value: unknown): FakeState | undefined {
  const parsed = FakeStateSchema.safeParse(value);
  return parsed.success ? parsed.data : undefined;
}
