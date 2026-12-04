import { partialDataOf, serializeError, round } from "./errors";
import { isSetSupported } from "./office";
import type { HostKind, Probe, ProbeContext, ProbeResult } from "./types";

export interface RunnerHooks {
  onStart(probe: Probe): void;
  onFinish(probe: Probe, result: ProbeResult): void;
  onStatus(probe: Probe, message: string): void;
  prompt(probe: Probe, instructions: string, opts: { timeoutMs: number; startLabel: string }): Promise<boolean>;
}

export function missingRequirements(probe: Probe): string[] {
  return (probe.requires ?? []).filter(([name, v]) => !isSetSupported(name, v)).map(([name, v]) => `${name} ${v}`);
}

export async function runProbe(probe: Probe, host: HostKind, hooks: RunnerHooks): Promise<ProbeResult> {
  const startedAt = new Date().toISOString();
  hooks.onStart(probe);
  const base = { id: probe.id, title: probe.title, startedAt };

  const missing = missingRequirements(probe);
  if (missing.length) {
    const result: ProbeResult = {
      ...base,
      status: "skip",
      ms: 0,
      summary: `Requirement set not supported: ${missing.join(", ")}`,
      data: { missing },
    };
    hooks.onFinish(probe, result);
    return result;
  }

  const ctx: ProbeContext = {
    host,
    origin: location.origin,
    status: (message) => hooks.onStatus(probe, message),
    prompt: (instructions, opts) =>
      hooks.prompt(probe, instructions, { timeoutMs: opts?.timeoutMs ?? 120_000, startLabel: opts?.startLabel ?? "Continue" }),
    wait: async (ms, label) => {
      const end = Date.now() + ms;
      for (;;) {
        const left = end - Date.now();
        if (left <= 0) break;
        hooks.onStatus(probe, `${label ?? "Waiting"}… ${Math.ceil(left / 1000)} s`);
        await new Promise((r) => setTimeout(r, Math.min(250, left)));
      }
    },
  };

  if (probe.interactive) {
    const go = await hooks.prompt(probe, probe.interactive.instructions, {
      timeoutMs: probe.interactive.timeoutMs ?? 180_000,
      startLabel: "Start",
    });
    if (!go) {
      const result: ProbeResult = { ...base, status: "skip", ms: 0, summary: "Skipped by user (or prompt timed out)", data: null };
      hooks.onFinish(probe, result);
      return result;
    }
  }

  const t0 = performance.now();
  let result: ProbeResult;
  try {
    const outcome = await probe.run(ctx);
    result = { ...base, ...outcome, ms: round(performance.now() - t0) };
  } catch (e) {
    const partial = partialDataOf(e);
    const error = serializeError(partial.error);
    result = {
      ...base,
      status: "error",
      ms: round(performance.now() - t0),
      summary: `${error.code ?? error.name ?? "Error"}: ${error.message}`,
      data: partial.data,
      error,
    };
  }
  hooks.onFinish(probe, result);
  return result;
}
