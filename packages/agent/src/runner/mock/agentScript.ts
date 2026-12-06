import type { AgentStepEvent, SnapshotParagraph, Suggestion } from "@counsel/shared";
import type { MockRule, MockScript } from "../../catalog/agentCatalog";
import { DEFAULT_MATTER } from "../../config";
import { buildEditSuggestion, buildFlagSuggestion, type Rejected } from "../../edits/suggestionBuilder";
import type { LibraryDocument } from "../../library/library";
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
type Vars = Record<"paragraphs" | "source" | "matter" | "count", string>;

const MAX_LABEL_LENGTH = 120;
const NO_SOURCE_MESSAGE = "This agent needs a source, and the Library has none to use.";

interface Match {
  paragraph: SnapshotParagraph;
  /** The text to change or flag. */
  text: string;
  /** Where `text` starts in the paragraph. */
  offset: number;
}

const render = (template: string, vars: Vars): string =>
  template.replace(/\{(paragraphs|source|matter|count)\}/gu, (_match, key: keyof Vars) => vars[key]);

const clip = (label: string): string =>
  label.length <= MAX_LABEL_LENGTH ? label : `${label.slice(0, MAX_LABEL_LENGTH - 1)}…`;

/** The attached sources; with none, a required source falls back on the default matter's term sheet. */
function resolveSources(ctx: RunContext): { documents: LibraryDocument[]; fallback?: LibraryDocument } | undefined {
  if (ctx.sources.length > 0) return { documents: ctx.sources };
  const needsSource = ctx.agent?.needs.some((need) => need.kind === "source" && need.required) ?? false;
  if (!needsSource) return { documents: [] };
  const fallback = ctx.library.firstOfType(DEFAULT_MATTER, "termSheet");
  return fallback === undefined ? undefined : { documents: [fallback], fallback };
}

/** The rule's first match in document order: capture group 1 if it took part, else the whole match. */
function firstMatch(paragraphs: readonly SnapshotParagraph[], rule: MockRule): Match | undefined {
  const pattern = new RegExp(rule.match, "du");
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

/** One suggestion per rule that matches, in rule order; rejections are logged by rule id and code only. */
function buildSuggestions(
  ctx: RunContext,
  rules: MockRule[],
  sources: LibraryDocument[],
  context: string,
): Suggestion[] {
  const suggestions: Suggestion[] = [];
  for (const rule of rules) {
    const match = firstMatch(ctx.snapshot.paragraphs, rule);
    if (match === undefined) continue;
    const result = buildRule(ctx, rule, match, { index: suggestions.length + 1, sources, context });
    if ("rejected" in result) {
      ctx.log.warn({ runId: ctx.runId, ruleId: rule.id, reason: result.rejected }, "mock rule rejected");
    } else {
      suggestions.push(result);
    }
  }
  return suggestions;
}

/**
 * Runs an agent's mock script: its steps, then the answer, then one suggestion per matching rule, spaced by
 * `suggestionDelayMs`. Scenarios as for the general assistant: `slow` delays the start, `error` fails after the
 * first step.
 */
export async function runAgentScript(ctx: RunContext, script: MockScript, timing: MockTiming): Promise<void> {
  const scenario = scenarioOf(ctx);
  if (scenario === "slow") await sleep(SLOW_START_MS, ctx.signal);
  if (ctx.signal.aborted) return;

  const sources = resolveSources(ctx);
  if (sources === undefined) {
    ctx.fail("server_error", NO_SOURCE_MESSAGE);
    return;
  }
  const matter = ctx.library.matter(DEFAULT_MATTER)?.name ?? DEFAULT_MATTER;
  // An edit whose numbers and dates appear here (e.g. taken from the term sheet) isn't tagged as risky.
  const context = [
    ctx.request.prompt,
    (ctx.agent?.instructions ?? []).join("\n"),
    ...sources.documents.map((document) => document.text),
  ].join("\n");
  const suggestions = buildSuggestions(ctx, script.rules, sources.documents, context);
  const vars: Vars = {
    paragraphs: String(ctx.snapshot.paragraphs.length),
    source: sources.documents[0]?.fileName ?? "",
    matter,
    count: String(suggestions.length),
  };

  const steps: Step[] = script.steps.map((template, index) => ({
    stepId: `step-${index + 1}`,
    kind: "thinking",
    label: render(template, vars),
  }));
  if (sources.fallback !== undefined) {
    steps.unshift({ stepId: "source", kind: "tool", label: `Using ${sources.fallback.fileName} from ${matter}` });
  }
  for (const [index, step] of steps.entries()) {
    const event = { type: "agent.step", ...step, label: clip(step.label) } as const;
    ctx.emit({ ...event, status: "started" });
    await sleep(timing.stepDelayMs, ctx.signal);
    if (ctx.signal.aborted) return;
    ctx.emit({ ...event, status: "done" });
    if (scenario === "error" && index === 0) {
      ctx.fail("provider_error", MOCK_ERROR_MESSAGE);
      return;
    }
  }

  const answer = render(suggestions.length > 0 ? script.answer : script.noFindings, vars);
  const deltaDelayMs = scenario === "slow" ? timing.deltaDelayMs * SLOW_DELAY_FACTOR : timing.deltaDelayMs;
  const random = mulberry32(seedFromInstruction(ctx.request.prompt));
  if (!(await streamAnswer(ctx, answer, deltaDelayMs, random))) return;

  for (const [index, suggestion] of suggestions.entries()) {
    if (index > 0) await sleep(timing.suggestionDelayMs, ctx.signal);
    if (ctx.signal.aborted) return;
    ctx.emit({ type: "suggestion", suggestion });
  }
  ctx.emit({ type: "run.completed", stats: { toolCalls: 0, citations: 0, edits: suggestions.length, findings: 0 } });
}
