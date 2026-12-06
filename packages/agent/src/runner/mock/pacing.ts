import type { RunContext } from "../types";

const MOCK_SCENARIOS = ["happy", "slow", "error"] as const;
export type MockScenario = (typeof MOCK_SCENARIOS)[number];

export interface MockTiming {
  /** Pause between answer deltas. */
  deltaDelayMs: number;
  /** How long each step runs before it is done. */
  stepDelayMs: number;
  /** Pause between suggestions. */
  suggestionDelayMs: number;
}

/** `slow` waits this long before the first step, then spaces answer deltas `SLOW_DELAY_FACTOR` times further apart. */
export const SLOW_START_MS = 5_000;
export const SLOW_DELAY_FACTOR = 3;
/** `error` fails the run with this message after the first step. */
export const MOCK_ERROR_MESSAGE = "The mock provider failed (error scenario).";

/** The `x-mock-scenario` the run asked for; anything unknown is `happy`. */
export const scenarioOf = (ctx: RunContext): MockScenario =>
  MOCK_SCENARIOS.find((scenario) => scenario === ctx.scenario) ?? "happy";

/** Resolves after `ms`, or as soon as `signal` aborts. */
export function sleep(ms: number, signal: AbortSignal): Promise<void> {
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

/** Emits `text` as answer deltas of 20–60 characters (sized by `random`), `delayMs` apart; false if aborted. */
export async function streamAnswer(
  ctx: RunContext,
  text: string,
  delayMs: number,
  random: () => number,
): Promise<boolean> {
  for (let at = 0; at < text.length; ) {
    if (at > 0) await sleep(delayMs, ctx.signal);
    if (ctx.signal.aborted) return false;
    const size = 20 + Math.floor(random() * 41);
    ctx.emit({ type: "answer.delta", text: text.slice(at, at + size) });
    at += size;
  }
  return !ctx.signal.aborted;
}
