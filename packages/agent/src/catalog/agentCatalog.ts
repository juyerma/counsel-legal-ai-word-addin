import fs from "node:fs";
import path from "node:path";
import { AgentInfo, QuestionOption } from "@counsel/shared";
import { parse } from "yaml";
import { z } from "zod";

/** Source questions are `source-1`, `source-2`, …; a script question may not take one of their ids. */
export const SOURCE_QUESTION_PREFIX = "source-";

function regexError(source: string): string | undefined {
  try {
    new RegExp(source, "u");
    return undefined;
  } catch (error) {
    return (error as Error).message;
  }
}

function checkRegex(match: string, ctx: z.RefinementCtx): void {
  const error = regexError(match);
  if (error !== undefined) ctx.addIssue({ code: "custom", path: ["match"], message: error });
}

function checkUniqueIds(items: { id: string }[], key: string, noun: string, ctx: z.RefinementCtx): void {
  const seen = new Set<string>();
  items.forEach((item, index) => {
    if (seen.has(item.id)) {
      ctx.addIssue({ code: "custom", path: [key, index, "id"], message: `Duplicate ${noun} id "${item.id}".` });
    }
    seen.add(item.id);
  });
}

/**
 * A question the script asks in the same round as its source questions. It has no default: Counsel never answers for
 * the lawyer, so a skipped question chooses no option.
 */
export const MockQuestion = z
  .strictObject({
    id: z
      .string()
      .min(1)
      .max(100)
      .refine((id) => !id.startsWith(SOURCE_QUESTION_PREFIX), {
        message: `Question ids starting with "${SOURCE_QUESTION_PREFIX}" are reserved for source questions.`,
      }),
    prompt: z.string().min(1).max(500),
    options: z.array(z.strictObject(QuestionOption.shape)).min(1).max(8),
    allowFreeText: z.boolean().default(false),
  })
  .superRefine((question, ctx) => checkUniqueIds(question.options, "options", "option", ctx));
export type MockQuestion = z.infer<typeof MockQuestion>;

/**
 * `match` is a JS regex source compiled with flag "u". Capture group 1, if present, is the text to change;
 * otherwise the whole match is. A paragraph rule acts on the first paragraph `match` matches: `insertParagraph` adds
 * `text` as a new paragraph `position` it (after, by default) and `deleteParagraph` deletes it. With `when`, the rule
 * runs only if the option chosen for that question is one of `options`; a skipped or typed answer chooses none.
 */
export const MockRule = z
  .strictObject({
    id: z.string().min(1),
    kind: z.enum(["edit", "flag", "insertParagraph", "deleteParagraph"]).default("edit"),
    title: z.string().min(1),
    match: z.string().min(1),
    replace: z.string().optional(),
    text: z.string().min(1).optional(),
    position: z.enum(["after", "before"]).optional(),
    rationale: z.string(),
    sourceQuote: z.string().optional(),
    when: z.strictObject({ question: z.string().min(1), options: z.array(z.string().min(1)).min(1) }).optional(),
  })
  .superRefine((rule, ctx) => {
    checkRegex(rule.match, ctx);
    const issue = (key: "replace" | "text" | "position", message: string): void =>
      ctx.addIssue({ code: "custom", path: [key], message });
    if (rule.kind === "edit" && rule.replace === undefined) issue("replace", "An edit rule needs `replace`.");
    if (rule.kind !== "edit" && rule.replace !== undefined) issue("replace", "Only an edit rule takes `replace`.");
    if (rule.kind === "insertParagraph" && rule.text === undefined) {
      issue("text", "An insertParagraph rule needs `text`.");
    }
    if (rule.kind !== "insertParagraph") {
      if (rule.text !== undefined) issue("text", "Only an insertParagraph rule takes `text`.");
      if (rule.position !== undefined) issue("position", "Only an insertParagraph rule takes `position`.");
    }
  });
export type MockRule = z.infer<typeof MockRule>;

/**
 * A term the script cites. `match` is a JS regex source compiled with flags "du"; its first match in document order
 * is quoted: capture group 1 if it took part, else the whole match.
 */
export const MockTerm = z
  .strictObject({ id: z.string().min(1), label: z.string().min(1), match: z.string().min(1) })
  .superRefine((term, ctx) => checkRegex(term.match, ctx));
export type MockTerm = z.infer<typeof MockTerm>;

/**
 * `steps`, `answer`, `noFindings` and `sourceMismatch` may use `{paragraphs}`, `{source}`, `{matter}`, `{terms}` and
 * `{need}` (the label of the need the first source meets, without its article). There is no count: the suggestions
 * card counts the suggestions, with plural forms. `needsSource` replaces the sentence a run streams when a required
 * source is still missing after the questions; `sourceMismatch` the one it streams instead of `noFindings` when a
 * matching rule was dropped because the source lacks its quote.
 */
export const MockScript = z
  .strictObject({
    steps: z.array(z.string().min(1)).min(1),
    answer: z.string().min(1),
    noFindings: z.string().min(1),
    needsSource: z.string().min(1).optional(),
    sourceMismatch: z.string().min(1).optional(),
    questions: z.array(MockQuestion).default([]),
    rules: z.array(MockRule).default([]),
    terms: z.array(MockTerm).default([]),
  })
  .superRefine((script, ctx) => {
    checkUniqueIds(script.questions, "questions", "question", ctx);
    checkUniqueIds(script.rules, "rules", "rule", ctx);
    checkUniqueIds(script.terms, "terms", "term", ctx);
    const questions = new Map(script.questions.map((question) => [question.id, question]));
    script.rules.forEach(({ id, when }, index) => {
      if (when === undefined) return;
      const question = questions.get(when.question);
      if (question === undefined) {
        ctx.addIssue({
          code: "custom",
          path: ["rules", index, "when", "question"],
          message: `The rule "${id}" names an unknown question "${when.question}".`,
        });
        return;
      }
      when.options.forEach((option, at) => {
        if (!question.options.some((candidate) => candidate.id === option)) {
          ctx.addIssue({
            code: "custom",
            path: ["rules", index, "when", "options", at],
            message: `The question "${question.id}" has no option "${option}".`,
          });
        }
      });
    });
  });
export type MockScript = z.infer<typeof MockScript>;

export type AgentDefinition = AgentInfo & { mock?: MockScript };

// Strict, so a misspelt key fails startup instead of being silently dropped.
const AgentFile = z.strictObject({ ...AgentInfo.shape, id: z.string().min(1), mock: MockScript.optional() });

export interface AgentCatalog {
  /** Every agent, in file-name order, without its mock script. */
  list(): AgentInfo[];
  get(id: string): AgentDefinition | undefined;
}

function readAgentFile(file: string, name: string): AgentDefinition {
  let data: unknown;
  try {
    data = parse(fs.readFileSync(file, "utf8"));
  } catch (error) {
    throw new Error(`Agent file ${name} is not valid YAML: ${(error as Error).message}`, { cause: error });
  }
  const result = AgentFile.safeParse(data);
  if (!result.success) throw new Error(`Agent file ${name} is invalid:\n${z.prettifyError(result.error)}`);
  return result.data;
}

/** Loads every `*.yaml` in `dir`; a malformed or invalid file throws an error naming it. */
export function loadAgentCatalog(dir: string): AgentCatalog {
  const names = fs
    .readdirSync(dir, { withFileTypes: true })
    .filter((entry) => entry.isFile() && entry.name.endsWith(".yaml"))
    .map((entry) => entry.name)
    .sort();

  const agents = new Map<string, AgentDefinition>();
  const fileOf = new Map<string, string>();
  for (const name of names) {
    const agent = readAgentFile(path.join(dir, name), name);
    const previous = fileOf.get(agent.id);
    if (previous !== undefined) {
      throw new Error(`Agent files ${previous} and ${name} both define the id "${agent.id}".`);
    }
    agents.set(agent.id, agent);
    fileOf.set(agent.id, name);
  }

  // AgentInfo strips unknown keys, so the listed agents leave out `mock`.
  const infos = [...agents.values()].map((agent) => AgentInfo.parse(agent));
  return {
    list: () => [...infos],
    get: (id) => agents.get(id),
  };
}
