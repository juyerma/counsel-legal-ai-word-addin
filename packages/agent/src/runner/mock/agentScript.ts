import type {
  AgentInfo,
  AgentStepEvent,
  CitationEvent,
  QuestionAnswer,
  RunEvent,
  SnapshotParagraph,
  Suggestion,
} from "@counsel/shared";
import {
  SOURCE_QUESTION_PREFIX,
  type MockQuestion,
  type MockRule,
  type MockScript,
  type MockTerm,
} from "../../catalog/agentCatalog";
import {
  buildEditSuggestion,
  buildFlagSuggestion,
  SOURCE_QUOTE_NOT_FOUND,
  type Rejected,
} from "../../edits/suggestionBuilder";
import type { LibraryDocument } from "../../library/library";
import type { QuestionSpec } from "../../runs/questions";
import { validateCitation } from "../citations";
import type { RunContext } from "../types";
import {
  MOCK_ERROR_MESSAGE,
  SLOW_DELAY_FACTOR,
  SLOW_START_MS,
  scenarioOf,
  sleep,
  streamAnswer,
  type MockTiming,
} from "./pacing";
import { mulberry32, seedFromInstruction } from "./prng";

type Step = Pick<AgentStepEvent, "stepId" | "kind" | "label">;
type Vars = Record<"paragraphs" | "source" | "matter" | "count" | "terms" | "need", string>;
type SourceNeed = AgentInfo["needs"][number];
type Answers = Map<string, QuestionAnswer>;

const MAX_LABEL_LENGTH = 120;
const MAX_QUOTE_LENGTH = 255;
/** A source question offers at most this many Library documents. */
const MAX_SOURCE_OPTIONS = 6;
const DEFAULT_SOURCE_QUESTION = "Which source should I use?";
const DEFAULT_SOURCE_MISMATCH =
  "{source} doesn't cover what this agent checks. Attach the right {need} from the Library and run again.";
const NO_MATTER = "this matter";
/** What `{need}` says when the agent has no need. */
const ANY_SOURCE = "source";

interface Match {
  paragraph: SnapshotParagraph;
  /** The text to change, flag or cite. */
  text: string;
  /** Where `text` starts in the paragraph. */
  offset: number;
}

/** The run's sources and answers once the lawyer has answered, or a required source that is still missing. */
type Gathered = { sources: LibraryDocument[]; answers: Answers } | { missing: SourceNeed };

const render = (template: string, vars: Vars): string =>
  template.replace(/\{(paragraphs|source|matter|count|terms|need)\}/gu, (_match, key: keyof Vars) => vars[key]);

const clip = (label: string): string =>
  label.length <= MAX_LABEL_LENGTH ? label : `${label.slice(0, MAX_LABEL_LENGTH - 1)}…`;

const lowerFirst = (text: string): string => text.charAt(0).toLowerCase() + text.slice(1);

const completed = (citations: number, edits: number): RunEvent => ({
  type: "run.completed",
  stats: { toolCalls: 0, citations, edits, findings: 0 },
});

/** A need without a `docType` is met by any source. */
const meets = (need: SourceNeed, sources: readonly LibraryDocument[]): boolean =>
  need.docType === undefined ? sources.length > 0 : sources.some((source) => source.type === need.docType);

const requiredNeeds = (ctx: RunContext): SourceNeed[] => (ctx.agent?.needs ?? []).filter((need) => need.required);

/**
 * The Library documents that could meet `need`, none without a `docType`: those holding one of the script's source
 * quotes first, so the first option is one the rules can cite, then the others; each part in Library order (the
 * request matter's, then firm-wide, newest first).
 */
function candidatesFor(ctx: RunContext, script: MockScript, need: SourceNeed): LibraryDocument[] {
  if (need.docType === undefined) return [];
  const quotes = script.rules.flatMap(({ sourceQuote }) => (sourceQuote === undefined ? [] : [sourceQuote]));
  const covers = (document: LibraryDocument): boolean => quotes.some((quote) => document.text.includes(quote));
  const documents = ctx.library.ofType(need.docType, ctx.request.matterId);
  const ordered = [...documents.filter(covers), ...documents.filter((document) => !covers(document))];
  return ordered.slice(0, MAX_SOURCE_OPTIONS);
}

const questionSpec = (question: MockQuestion): QuestionSpec => ({
  questionId: question.id,
  prompt: question.prompt,
  options: question.options,
  allowFreeText: question.allowFreeText,
});

/** Emits the step started, waits `stepDelayMs`, then emits it done; false if the run was stopped meanwhile. */
async function runStep(ctx: RunContext, step: Step, timing: MockTiming): Promise<boolean> {
  const event = { type: "agent.step", ...step, label: clip(step.label) } as const;
  ctx.emit({ ...event, status: "started" });
  await sleep(timing.stepDelayMs, ctx.signal);
  if (ctx.signal.aborted) return false;
  ctx.emit({ ...event, status: "done" });
  return true;
}

/**
 * Asks, in one round, which Library document to use for each required source the attached ones don't provide,
 * along with the script's own questions, then adds each chosen document with a "Using" step. A required source no
 * Library document could provide ends the run before anything is asked. Undefined if the run was stopped; rejects
 * as `ctx.ask` does.
 */
async function gatherSources(ctx: RunContext, script: MockScript, timing: MockTiming): Promise<Gathered | undefined> {
  const missing = requiredNeeds(ctx)
    .filter((need) => !meets(need, ctx.sources))
    .map((need) => ({ need, candidates: candidatesFor(ctx, script, need) }));
  const unanswerable = missing.find(({ candidates }) => candidates.length === 0);
  if (unanswerable !== undefined) return { missing: unanswerable.need };

  const sourceQuestions: QuestionSpec[] = missing.map(({ need, candidates }, index) => ({
    questionId: `${SOURCE_QUESTION_PREFIX}${index + 1}`,
    prompt: need.question ?? DEFAULT_SOURCE_QUESTION,
    options: candidates.map((document) => ({ id: document.id, label: document.title })),
    allowFreeText: false,
  }));
  const questions = [...sourceQuestions, ...script.questions.map(questionSpec)];
  const answers = questions.length === 0 ? new Map<string, QuestionAnswer>() : await ctx.ask(questions);
  if (ctx.signal.aborted) return undefined;

  const sources = [...ctx.sources];
  for (const { questionId } of sourceQuestions) {
    const answer = answers.get(questionId);
    const document = answer !== undefined && "optionId" in answer ? ctx.library.get(answer.optionId) : undefined;
    if (document === undefined) continue;
    if (!(await runStep(ctx, { stepId: questionId, kind: "tool", label: `Using ${document.fileName}` }, timing))) {
      return undefined;
    }
    sources.push(document);
  }
  const unmet = requiredNeeds(ctx).find((need) => !meets(need, sources));
  return unmet === undefined ? { sources, answers } : { missing: unmet };
}

/** The option chosen for `question`: a skipped question counts as its default, typed text as no option. */
function choiceOf(question: MockQuestion, answer: QuestionAnswer | undefined): string | undefined {
  if (answer === undefined || "skipped" in answer) return question.default;
  return "optionId" in answer ? answer.optionId : undefined;
}

/** A rule without `when` always runs; one with it runs only if its question's choice is one of `when.options`. */
function applies(rule: MockRule, questions: readonly MockQuestion[], answers: Answers): boolean {
  if (rule.when === undefined) return true;
  const { question: questionId, options } = rule.when;
  const question = questions.find((candidate) => candidate.id === questionId);
  const choice = question === undefined ? undefined : choiceOf(question, answers.get(questionId));
  return choice !== undefined && options.includes(choice);
}

/** The pattern's first match in document order: capture group 1 if it took part, else the whole match. */
function firstMatch(paragraphs: readonly SnapshotParagraph[], source: string): Match | undefined {
  const pattern = new RegExp(source, "du");
  for (const paragraph of paragraphs) {
    const match = pattern.exec(paragraph.text);
    if (match === null) continue;
    const group = match[1] === undefined ? 0 : 1;
    return { paragraph, text: match[group] ?? match[0], offset: match.indices?.[group]?.[0] ?? match.index };
  }
  return undefined;
}

/** Which occurrence of `find` starts at `offset`, counted as compileQuotedEdit counts them (non-overlapping). */
function occurrenceAt(text: string, find: string, offset: number): number | undefined {
  let occurrence = 0;
  for (let at = text.indexOf(find); at !== -1 && at <= offset; at = text.indexOf(find, at + find.length)) {
    occurrence += 1;
    if (at === offset) return occurrence;
  }
  return undefined;
}

function buildRule(
  ctx: RunContext,
  rule: MockRule,
  match: Match,
  input: { index: number; sources: LibraryDocument[]; context: string },
): Suggestion | Rejected {
  if (match.text === "") return { rejected: "empty_match" };
  const { sourceQuote } = rule;
  // The first source that has the quote; failing that, the first source, which the builder then rejects.
  const source =
    sourceQuote === undefined
      ? undefined
      : (input.sources.find((document) => document.text.includes(sourceQuote)) ?? input.sources[0]);
  const common = {
    runId: ctx.runId,
    index: input.index,
    paragraph: match.paragraph,
    title: rule.title,
    rationale: rule.rationale,
    source,
    sourceQuote,
    context: input.context,
  };
  if (rule.kind === "flag") return buildFlagSuggestion({ ...common, quote: match.text });
  if (rule.replace === undefined) return { rejected: "no_replace" };
  const occurrence = occurrenceAt(match.paragraph.text, match.text, match.offset);
  if (occurrence === undefined) return { rejected: "unaligned_match" };
  return buildEditSuggestion({ ...common, find: match.text, replace: rule.replace, occurrence });
}

/**
 * One suggestion per rule that matches, in rule order, and the codes of the matching rules rejected, also in rule
 * order. Rejections are logged by rule id and code only.
 */
function buildSuggestions(
  ctx: RunContext,
  rules: MockRule[],
  sources: LibraryDocument[],
  context: string,
): { suggestions: Suggestion[]; rejected: string[] } {
  const suggestions: Suggestion[] = [];
  const rejected: string[] = [];
  for (const rule of rules) {
    const match = firstMatch(ctx.snapshot.paragraphs, rule.match);
    if (match === undefined) continue;
    const result = buildRule(ctx, rule, match, { index: suggestions.length + 1, sources, context });
    if ("rejected" in result) {
      ctx.log.warn({ runId: ctx.runId, ruleId: rule.id, reason: result.rejected }, "mock rule rejected");
      rejected.push(result.rejected);
    } else {
      suggestions.push(result);
    }
  }
  return { suggestions, rejected };
}

/** One citation per term that matches, in term order, with its answer line; rejections are logged by term id. */
function citeTerms(ctx: RunContext, terms: readonly MockTerm[]): { citations: CitationEvent[]; lines: string[] } {
  const citations: CitationEvent[] = [];
  const lines: string[] = [];
  for (const term of terms) {
    const match = firstMatch(ctx.snapshot.paragraphs, term.match);
    if (match === undefined) continue;
    const { paragraph, text: quote } = match;
    if (quote.length > MAX_QUOTE_LENGTH || !validateCitation(ctx.snapshot, paragraph.pid, quote)) {
      ctx.log.warn({ runId: ctx.runId, termId: term.id, reason: "invalid_citation" }, "mock term not cited");
      continue;
    }
    const citationId = `${ctx.runId}-c${citations.length + 1}`;
    citations.push({ type: "citation", citationId, pid: paragraph.pid, quote });
    lines.push(`- ${term.label}: ${quote}`);
  }
  return { citations, lines };
}

/**
 * The need `source` meets (else the agent's first), named to follow "the right": without its article, so "An NDA
 * playbook" becomes "NDA playbook"; a label without one loses its capital.
 */
function needNoun(ctx: RunContext, source: LibraryDocument | undefined): string {
  const needs = ctx.agent?.needs ?? [];
  const need = needs.find(({ docType }) => docType === undefined || docType === source?.type) ?? needs[0];
  if (need === undefined) return ANY_SOURCE;
  return /^(?:an?|the)\s+(.+)$/iu.exec(need.label)?.[1] ?? lowerFirst(need.label);
}

/** The request's matter, else the first source's, else "this matter". */
function matterName(ctx: RunContext, sources: readonly LibraryDocument[]): string {
  const nameOf = (id?: string): string | undefined => (id === undefined ? undefined : ctx.library.matter(id)?.name);
  return nameOf(ctx.request.matterId) ?? nameOf(sources[0]?.matter) ?? NO_MATTER;
}

/**
 * Runs an agent's mock script. First one round of questions: which Library document to use for each required
 * source that isn't attached, and the script's own questions. With a required source still missing, it says what it
 * needs and completes. Otherwise its steps, a citation per matching term, the answer, then one suggestion per
 * matching rule the answers allow, spaced by `suggestionDelayMs`. With neither, it says nothing needs changing,
 * unless a matching rule was dropped because the source lacks its quote: then it says the source doesn't cover what
 * the agent checks. Scenarios as for the general assistant: `slow` delays the start, `error` fails after the
 * script's first step.
 */
export async function runAgentScript(ctx: RunContext, script: MockScript, timing: MockTiming): Promise<void> {
  const scenario = scenarioOf(ctx);
  if (scenario === "slow") await sleep(SLOW_START_MS, ctx.signal);
  if (ctx.signal.aborted) return;
  const deltaDelayMs = scenario === "slow" ? timing.deltaDelayMs * SLOW_DELAY_FACTOR : timing.deltaDelayMs;
  const random = mulberry32(seedFromInstruction(ctx.request.prompt));
  const say = (text: string): Promise<boolean> => streamAnswer(ctx, text, deltaDelayMs, random);

  const gathered = await gatherSources(ctx, script, timing);
  if (gathered === undefined) return;
  if ("missing" in gathered) {
    const need = lowerFirst(gathered.missing.label);
    const sentence =
      script.needsSource ?? `I need ${need} to run this agent. Attach one from the Library and run again.`;
    if (await say(sentence)) ctx.emit(completed(0, 0));
    return;
  }

  const { sources, answers } = gathered;
  // Backs the numbers and dates of edits that cite no source quote, so they aren't tagged as risky.
  const context = [
    ctx.request.prompt,
    (ctx.agent?.instructions ?? []).join("\n"),
    ...sources.map((document) => document.text),
  ].join("\n");
  const rules = script.rules.filter((rule) => applies(rule, script.questions, answers));
  const { suggestions, rejected } = buildSuggestions(ctx, rules, sources, context);
  const terms = citeTerms(ctx, script.terms);
  const vars: Vars = {
    paragraphs: String(ctx.snapshot.paragraphs.length),
    source: sources[0]?.fileName ?? "",
    matter: matterName(ctx, sources),
    count: String(suggestions.length),
    terms: terms.lines.join("\n"),
    need: needNoun(ctx, sources[0]),
  };

  for (const [index, template] of script.steps.entries()) {
    const step: Step = { stepId: `step-${index + 1}`, kind: "thinking", label: render(template, vars) };
    if (!(await runStep(ctx, step, timing))) return;
    if (scenario === "error" && index === 0) {
      ctx.fail("provider_error", MOCK_ERROR_MESSAGE);
      return;
    }
  }

  for (const citation of terms.citations) ctx.emit(citation);
  const found = suggestions.length > 0 || terms.citations.length > 0;
  // Nothing drafted because the source lacks the quotes of rules that matched: the document wasn't compared with
  // anything, so saying it already matches would be wrong.
  const uncovered = sources.length > 0 && rejected.includes(SOURCE_QUOTE_NOT_FOUND);
  const nothing = uncovered ? (script.sourceMismatch ?? DEFAULT_SOURCE_MISMATCH) : script.noFindings;
  if (!(await say(render(found ? script.answer : nothing, vars)))) return;

  for (const [index, suggestion] of suggestions.entries()) {
    if (index > 0) await sleep(timing.suggestionDelayMs, ctx.signal);
    if (ctx.signal.aborted) return;
    ctx.emit({ type: "suggestion", suggestion });
  }
  ctx.emit(completed(terms.citations.length, suggestions.length));
}
