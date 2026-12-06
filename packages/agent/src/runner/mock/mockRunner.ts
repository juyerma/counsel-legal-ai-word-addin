import type { AgentStepEvent, SnapshotParagraph } from "@counsel/shared";
import { validateCitation } from "../citations";
import type { AgentRunner, RunContext } from "../types";
import { mulberry32, seedFromInstruction } from "./prng";

const MOCK_SCENARIOS = ["happy", "slow", "error"] as const;
export type MockScenario = (typeof MOCK_SCENARIOS)[number];

export interface MockRunnerOptions {
  /** Pause between answer deltas; default 40. */
  deltaDelayMs?: number;
  /** How long each step runs before it is done; default 300. */
  stepDelayMs?: number;
  /** Pause between suggestions; default 150. */
  suggestionDelayMs?: number;
}

type MockTiming = Required<MockRunnerOptions>;

const SLOW_START_MS = 5_000;
const SLOW_DELAY_FACTOR = 3;
const MAX_QUOTE_LENGTH = 255;
const ANSWER_PREFIX = "Based on the clauses I read: ";
const QUOTE_SEPARATOR = " … ";
const NO_QUOTES_ANSWER = "I couldn't find any clause text to quote.";
const ERROR_MESSAGE = "The mock provider failed (error scenario).";

type Step = Pick<AgentStepEvent, "stepId" | "kind" | "label">;

const WRITE_STEP: Step = { stepId: "write", kind: "writing", label: "Writing the answer" };

const readStep = (count: number): Step => ({
  stepId: "read",
  kind: "thinking",
  label: `Read the whole document · ${count} ${count === 1 ? "paragraph" : "paragraphs"}`,
});

/** Resolves after `ms`, or as soon as `signal` aborts. */
function sleep(ms: number, signal: AbortSignal): Promise<void> {
  if (ms <= 0 || signal.aborted) return Promise.resolve();
  return new Promise((resolve) => {
    const finish = (): void => {
      clearTimeout(timer);
      signal.removeEventListener("abort", finish);
      resolve();
    };
    const timer = setTimeout(finish, ms);
    signal.addEventListener("abort", finish, { once: true });
  });
}

const isNumberedOrHeading = (p: SnapshotParagraph): boolean =>
  p.headingLevel !== undefined || p.listString !== undefined;

/**
 * 2–4 consecutive paragraphs with a heading level or a list number, or the first paragraphs when there are none.
 * Paragraphs without text have nothing to cite, so they are never chosen.
 */
function chooseParagraphs(paragraphs: readonly SnapshotParagraph[], random: () => number): SnapshotParagraph[] {
  const wanted = 2 + Math.floor(random() * 3);
  const withText = paragraphs.filter((p) => p.text.trim() !== "");
  const numbered = withText.filter(isNumberedOrHeading);
  if (numbered.length === 0) return withText.slice(0, wanted);
  const count = Math.min(wanted, numbered.length);
  const start = Math.floor(random() * (numbered.length - count + 1));
  return numbered.slice(start, start + count);
}

/** The first sentence, without surrounding whitespace, cut at 255 characters; always a substring of `text`. */
function firstSentence(text: string): string {
  const body = text.trimStart();
  const end = /[.!?](?=\s|$)/.exec(body);
  return (end === null ? body : body.slice(0, end.index + 1)).trimEnd().slice(0, MAX_QUOTE_LENGTH);
}

/** The general assistant: reads the snapshot, cites a few clauses and streams an answer quoting them. */
class GeneralAssistant {
  private readonly scenario: MockScenario;
  private readonly random: () => number;

  constructor(
    private readonly ctx: RunContext,
    private readonly timing: MockTiming,
  ) {
    this.scenario = MOCK_SCENARIOS.find((scenario) => scenario === ctx.scenario) ?? "happy";
    this.random = mulberry32(seedFromInstruction(ctx.request.prompt));
  }

  async run(): Promise<void> {
    const { ctx, timing } = this;
    const slow = this.scenario === "slow";
    if (slow) await sleep(SLOW_START_MS, ctx.signal);
    if (ctx.signal.aborted) return;

    const { paragraphs } = ctx.snapshot;
    const read = readStep(paragraphs.length);
    this.step(read, "started");
    await sleep(timing.stepDelayMs, ctx.signal);
    if (ctx.signal.aborted) return;
    this.step(read, "done");
    if (this.scenario === "error") {
      ctx.fail("provider_error", ERROR_MESSAGE);
      return;
    }

    this.step(WRITE_STEP, "started");
    const quotes: string[] = [];
    for (const paragraph of chooseParagraphs(paragraphs, this.random)) {
      const quote = firstSentence(paragraph.text);
      if (!validateCitation(ctx.snapshot, paragraph.pid, quote)) continue;
      quotes.push(quote);
      ctx.emit({ type: "citation", citationId: `${ctx.runId}-c${quotes.length}`, pid: paragraph.pid, quote });
    }

    const answer = quotes.length > 0 ? ANSWER_PREFIX + quotes.join(QUOTE_SEPARATOR) : NO_QUOTES_ANSWER;
    const delayMs = slow ? timing.deltaDelayMs * SLOW_DELAY_FACTOR : timing.deltaDelayMs;
    for (let at = 0; at < answer.length; ) {
      if (at > 0) await sleep(delayMs, ctx.signal);
      if (ctx.signal.aborted) return;
      const size = 20 + Math.floor(this.random() * 41);
      ctx.emit({ type: "answer.delta", text: answer.slice(at, at + size) });
      at += size;
    }

    this.step(WRITE_STEP, "done");
    ctx.emit({ type: "run.completed", stats: { toolCalls: 0, citations: quotes.length, edits: 0, findings: 0 } });
  }

  private step(step: Step, status: AgentStepEvent["status"]): void {
    this.ctx.emit({ type: "agent.step", ...step, status });
  }
}

/**
 * A deterministic scripted agent seeded by the prompt. Every run, with or without an agent, gets the general
 * assistant for now.
 */
export function createMockRunner(opts: MockRunnerOptions = {}): AgentRunner {
  const timing: MockTiming = {
    deltaDelayMs: opts.deltaDelayMs ?? 40,
    stepDelayMs: opts.stepDelayMs ?? 300,
    suggestionDelayMs: opts.suggestionDelayMs ?? 150,
  };
  return { run: (ctx) => new GeneralAssistant(ctx, timing).run() };
}
