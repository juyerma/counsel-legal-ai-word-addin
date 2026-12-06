import { z } from "zod";

const Id = z.string().min(1).max(100);

export const QuestionOption = z.object({
  id: Id,
  label: z.string().min(1).max(200),
});
export type QuestionOption = z.infer<typeof QuestionOption>;

/** `index` and `total` count from 1 across the questions asked together. */
export const QuestionEvent = z
  .object({
    type: z.literal("question"),
    questionId: Id,
    index: z.number().int().min(1),
    total: z.number().int().min(1),
    prompt: z.string().min(1).max(500),
    options: z.array(QuestionOption).max(8),
    allowFreeText: z.boolean(),
  })
  .refine((question) => question.index <= question.total, { message: "index must be ≤ total", path: ["index"] });
export type QuestionEvent = z.infer<typeof QuestionEvent>;

const answers = {
  option: { optionId: Id },
  text: { text: z.string().min(1).max(2000) },
  skipped: { skipped: z.literal(true) },
};

// Strict, so an answer carrying more than one of optionId, text and skipped is refused, not stripped.
export const QuestionAnswer = z.union([
  z.strictObject(answers.option),
  z.strictObject(answers.text),
  z.strictObject(answers.skipped),
]);
export type QuestionAnswer = z.infer<typeof QuestionAnswer>;

export const AnswerRequest = z.union([
  z.strictObject({ questionId: Id, ...answers.option }),
  z.strictObject({ questionId: Id, ...answers.text }),
  z.strictObject({ questionId: Id, ...answers.skipped }),
]);
export type AnswerRequest = z.infer<typeof AnswerRequest>;
