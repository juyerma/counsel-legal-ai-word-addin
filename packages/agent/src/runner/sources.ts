import type { AgentInfo, AgentStepEvent, QuestionAnswer, RunEvent } from "@counsel/shared";
import { SOURCE_QUESTION_PREFIX } from "../catalog/agentCatalog";
import type { LibraryDocument } from "../library/library";
import { findInjection } from "../runs/injection";
import type { QuestionSpec } from "../runs/questions";
import type { RunContext } from "./types";

export type SourceNeed = AgentInfo["needs"][number];

/** The run's sources and answers once the lawyer has answered, or a required source that is still missing. */
export type Gathered = { sources: LibraryDocument[]; answers: Map<string, QuestionAnswer> } | { missing: SourceNeed };

export type SourceStep = Pick<AgentStepEvent, "stepId" | "kind" | "label">;

export interface GatherOptions {
  /** Library documents holding one of these quotes are offered first. */
  quotes?: readonly string[];
  /** Asked in the same round as the source questions, after them. */
  questions?: readonly QuestionSpec[];
  /** Runs a step to started, then done; false if the run was stopped meanwhile. */
  step(step: SourceStep): Promise<boolean>;
}

/** A source question offers at most this many Library documents. */
const MAX_SOURCE_OPTIONS = 6;
const DEFAULT_SOURCE_QUESTION = "Which source should I use?";

/** A need without a `docType` is met by any source. */
export const meets = (need: SourceNeed, sources: readonly LibraryDocument[]): boolean =>
  need.docType === undefined ? sources.length > 0 : sources.some((source) => source.type === need.docType);

export const requiredNeeds = (ctx: RunContext): SourceNeed[] =>
  (ctx.agent?.needs ?? []).filter((need) => need.required);

/**
 * The Library documents that could meet `need`, none without a `docType`: those holding one of `quotes` first, so
 * the first option is one that can be cited, then the others; each part in Library order (the request matter's,
 * then firm-wide, newest first).
 */
export function candidatesFor(ctx: RunContext, need: SourceNeed, quotes: readonly string[] = []): LibraryDocument[] {
  if (need.docType === undefined) return [];
  const covers = (document: LibraryDocument): boolean => quotes.some((quote) => document.text.includes(quote));
  const documents = ctx.library.ofType(need.docType, ctx.request.matterId);
  const ordered = [...documents.filter(covers), ...documents.filter((document) => !covers(document))];
  return ordered.slice(0, MAX_SOURCE_OPTIONS);
}

/**
 * Asks, in one round, which Library document to use for each required source the attached ones don't provide,
 * along with `questions`, then adds each chosen document with a "Using" step. A required source no Library document
 * could provide ends the gathering before anything is asked. Undefined if the run was stopped; rejects as `ctx.ask`
 * does.
 */
export async function gatherSources(ctx: RunContext, opts: GatherOptions): Promise<Gathered | undefined> {
  const missing = requiredNeeds(ctx)
    .filter((need) => !meets(need, ctx.sources))
    .map((need) => ({ need, candidates: candidatesFor(ctx, need, opts.quotes) }));
  const unanswerable = missing.find(({ candidates }) => candidates.length === 0);
  if (unanswerable !== undefined) return { missing: unanswerable.need };

  const sourceQuestions: QuestionSpec[] = missing.map(({ need, candidates }, index) => ({
    questionId: `${SOURCE_QUESTION_PREFIX}${index + 1}`,
    prompt: need.question ?? DEFAULT_SOURCE_QUESTION,
    options: candidates.map((document) => ({ id: document.id, label: document.title })),
    allowFreeText: false,
  }));
  const questions = [...sourceQuestions, ...(opts.questions ?? [])];
  const answers = questions.length === 0 ? new Map<string, QuestionAnswer>() : await ctx.ask(questions);
  if (ctx.signal.aborted) return undefined;

  const sources = [...ctx.sources];
  for (const { questionId } of sourceQuestions) {
    const answer = answers.get(questionId);
    const document = answer !== undefined && "optionId" in answer ? ctx.library.get(answer.optionId) : undefined;
    if (document === undefined) continue;
    if (!(await opts.step({ stepId: questionId, kind: "tool", label: `Using ${document.fileName}` }))) {
      return undefined;
    }
    sources.push(document);
  }
  const unmet = requiredNeeds(ctx).find((need) => !meets(need, sources));
  return unmet === undefined ? { sources, answers } : { missing: unmet };
}

/**
 * Once the run's sources are settled: emits one `warning` when its document or any of `sources` (those it was given
 * and those the lawyer chose since) holds text that looks like instructions to an AI, with how many places do.
 */
export function warnOfInjection(
  ctx: RunContext,
  sources: readonly LibraryDocument[],
  emit: (event: RunEvent) => void = (event) => ctx.emit(event),
): void {
  const { places } = findInjection([
    ...ctx.snapshot.paragraphs.map((paragraph) => paragraph.text),
    ...sources.map((source) => source.text),
  ]);
  if (places > 0) emit({ type: "warning", code: "injection_suspected", detail: String(places) });
}

/** The sources a run settled on: those `gathered`, or the ones it was given when a required one is missing. */
export const settledSources = (ctx: RunContext, gathered: Gathered): readonly LibraryDocument[] =>
  "missing" in gathered ? ctx.sources : gathered.sources;

/**
 * What a run answers when a required source is still missing after the questions: the agent's own sentence (its
 * script's `needsSource`), else one naming the need.
 */
export function missingSourceAnswer(ctx: RunContext, need: SourceNeed): string {
  const label = need.label.charAt(0).toLowerCase() + need.label.slice(1);
  const sentence = `I need ${label} to run this agent. Attach one from the Library and run again.`;
  return ctx.agent?.mock?.needsSource ?? sentence;
}

/** The source that holds `quote`: the first that does; failing that, the first source, which the builders reject. */
export const sourceHolding = (sources: readonly LibraryDocument[], quote: string): LibraryDocument | undefined =>
  sources.find((document) => document.text.includes(quote)) ?? sources[0];

/**
 * What the run was given: the lawyer's prompt, the agent's instructions and the sources' text. It backs the numbers
 * and dates of edits that cite no source quote, so they aren't tagged as risky, and tells the output guard which
 * contacts the run already knew.
 */
export function contextOf(ctx: RunContext, sources: readonly LibraryDocument[]): string {
  const instructions = (ctx.agent?.instructions ?? []).join("\n");
  return [ctx.request.prompt, instructions, ...sources.map((document) => document.text)].join("\n");
}
