import {
  OutlineResult,
  ReadParagraphsResult,
  type AgentStepEvent,
  type GetOutlineArgs,
  type PaneToolName,
  type ReadParagraphsArgs,
} from "@counsel/shared";
import type { z } from "zod";
import { validateCitation } from "../citations";
import type { AgentRunner, RunContext } from "../types";
import { mulberry32, seedFromInstruction } from "./prng";

const MOCK_SCENARIOS = ["happy", "tool-error", "tool-timeout", "pane-disconnect", "slow"] as const;
export type MockScenario = (typeof MOCK_SCENARIOS)[number];

export interface MockRunnerOptions {
  /** Pause between answer deltas; default 40. */
  deltaDelayMs?: number;
}

const DEFAULT_DELTA_DELAY_MS = 40;
const SLOW_START_MS = 5_000;
const SLOW_DELAY_FACTOR = 3;
const OUTLINE_MAX_ITEMS = 50;
const MAX_LABEL_LENGTH = 120;
const MAX_QUOTE_LENGTH = 255;
const ANSWER_PREFIX = "Based on the clauses I read: ";
const QUOTE_SEPARATOR = " … ";
const NO_QUOTES_ANSWER = "I couldn't find any clause text to quote.";
const TIMEOUT_MESSAGE = "Word didn't respond in time.";

type Step = Pick<AgentStepEvent, "stepId" | "kind" | "label">;

const OUTLINE_STEP: Step = { stepId: "outline", kind: "tool", label: "Reading the outline" };
const WRITE_STEP: Step = { stepId: "write", kind: "writing", label: "Writing the answer" };

interface ReadPlan {
  label: string;
  args: z.input<typeof ReadParagraphsArgs>;
}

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

/** 2–4 consecutive outline items, or the first paragraphs when the outline is empty; undefined for no text. */
function planRead(outline: OutlineResult, random: () => number): ReadPlan | undefined {
  const wanted = 2 + Math.floor(random() * 3);
  const { items, paragraphCount } = outline;
  if (items.length > 0) {
    const count = Math.min(wanted, items.length);
    const start = Math.floor(random() * (items.length - count + 1));
    const chosen = items.slice(start, start + count);
    const first = chosen[0]?.label ?? "";
    const last = chosen.at(-1)?.label ?? "";
    const label = chosen.length === 1 ? `Reading clause ${first}` : `Reading clauses ${first}–${last}`;
    return { label: label.slice(0, MAX_LABEL_LENGTH), args: { pids: chosen.map((item) => item.pid) } };
  }
  if (paragraphCount === 0) return undefined;
  const count = Math.min(wanted, paragraphCount);
  return {
    label: count === 1 ? "Reading paragraph 1" : `Reading paragraphs 1–${count}`,
    args: { fromOrdinal: 0, count },
  };
}

/** The first sentence, without surrounding whitespace, cut at 255 characters; always a substring of `text`. */
function firstSentence(text: string): string {
  const body = text.trimStart();
  const end = /[.!?](?=\s|$)/.exec(body);
  return (end === null ? body : body.slice(0, end.index + 1)).trimEnd().slice(0, MAX_QUOTE_LENGTH);
}

/** One scripted Ask run: outline → read → cite → stream the answer. */
class MockAsk {
  private readonly scenario: MockScenario;
  private readonly random: () => number;
  private toolCalls = 0;

  constructor(
    private readonly ctx: RunContext,
    private readonly deltaDelayMs: number,
  ) {
    this.scenario = MOCK_SCENARIOS.find((scenario) => scenario === ctx.scenario) ?? "happy";
    this.random = mulberry32(seedFromInstruction(ctx.request.instruction));
  }

  async run(): Promise<void> {
    const { ctx } = this;
    const slow = this.scenario === "slow";
    if (slow) await sleep(SLOW_START_MS, ctx.signal);
    if (ctx.signal.aborted) return;

    // maxItems 0 breaks the tool contract, so the pane answers invalid_args.
    const outlineArgs: z.input<typeof GetOutlineArgs> = {
      maxItems: this.scenario === "tool-error" ? 0 : OUTLINE_MAX_ITEMS,
    };
    const outline = await this.toolStep(
      OUTLINE_STEP,
      "get_outline",
      outlineArgs,
      OutlineResult,
      "Could not read the document outline.",
    );
    if (outline === undefined) return;

    const plan = planRead(outline, this.random);
    const read =
      plan === undefined
        ? { paragraphs: [] }
        : await this.toolStep(
            { stepId: "read", kind: "tool", label: plan.label },
            "read_paragraphs",
            plan.args,
            ReadParagraphsResult,
            "Could not read the clauses.",
          );
    if (read === undefined) return;

    this.step(WRITE_STEP, "started");
    const quotes: string[] = [];
    for (const paragraph of read.paragraphs) {
      if ("missing" in paragraph) continue;
      const quote = firstSentence(paragraph.text);
      if (!validateCitation(ctx.served, paragraph.pid, quote)) continue;
      quotes.push(quote);
      ctx.emit({ type: "citation", citationId: `${ctx.runId}-c${quotes.length}`, pid: paragraph.pid, quote });
    }

    const answer = quotes.length > 0 ? ANSWER_PREFIX + quotes.join(QUOTE_SEPARATOR) : NO_QUOTES_ANSWER;
    const delayMs = slow ? this.deltaDelayMs * SLOW_DELAY_FACTOR : this.deltaDelayMs;
    for (let at = 0; at < answer.length; ) {
      if (at > 0) await sleep(delayMs, ctx.signal);
      if (ctx.signal.aborted) return;
      const size = 20 + Math.floor(this.random() * 41);
      ctx.emit({ type: "answer.delta", text: answer.slice(at, at + size) });
      at += size;
    }

    this.step(WRITE_STEP, "done");
    ctx.emit({
      type: "run.completed",
      stats: { toolCalls: this.toolCalls, citations: quotes.length, edits: 0, findings: 0 },
    });
  }

  private step(step: Step, status: AgentStepEvent["status"]): void {
    this.ctx.emit({ type: "agent.step", ...step, status });
  }

  /**
   * Runs one tool call as a step. Returns the parsed result, or undefined once the run has failed or ended:
   * a timeout fails with tool_timeout, any other error with provider_error, and cancellation emits nothing.
   */
  private async toolStep<T>(
    step: Step,
    name: PaneToolName,
    args: unknown,
    schema: z.ZodType<T>,
    failMessage: string,
  ): Promise<T | undefined> {
    const { ctx } = this;
    this.step(step, "started");
    this.toolCalls += 1;
    const outcome = await ctx.callTool(name, args);
    if (ctx.signal.aborted || (!outcome.ok && outcome.code === "cancelled")) return undefined;

    const parsed = outcome.ok ? schema.safeParse(outcome.result) : undefined;
    if (parsed?.success) {
      this.step(step, "done");
      return parsed.data;
    }
    this.step(step, "failed");
    if (!outcome.ok && outcome.code === "tool_timeout") ctx.fail("tool_timeout", TIMEOUT_MESSAGE);
    else ctx.fail("provider_error", failMessage);
    return undefined;
  }
}

/** A deterministic scripted Ask agent that drives the same pane tools as a real model; seeded by the instruction. */
export function createMockRunner(opts: MockRunnerOptions = {}): AgentRunner {
  const deltaDelayMs = opts.deltaDelayMs ?? DEFAULT_DELTA_DELAY_MS;
  return { run: (ctx) => new MockAsk(ctx, deltaDelayMs).run() };
}
