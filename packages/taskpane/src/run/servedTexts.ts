import type { ParagraphRead } from "@counsel/shared";

/** A paragraph's text as it was last served to the model in a run. */
export type ServedText = { text: string; hash: string; ordinal: number; servedAt: number };

export interface ServedTextRegister {
  /** Records `p` as served in `runId`; a later read of the same pid replaces it. */
  record(runId: string, p: ParagraphRead): void;
  get(runId: string, pid: string): ServedText | undefined;
  clear(runId: string): void;
}

export function createServedTextRegister(now: () => number = Date.now): ServedTextRegister {
  const runs = new Map<string, Map<string, ServedText>>();
  return {
    record(runId, p) {
      let texts = runs.get(runId);
      if (texts === undefined) {
        texts = new Map();
        runs.set(runId, texts);
      }
      texts.set(p.pid, { text: p.text, hash: p.textHash, ordinal: p.ordinal, servedAt: now() });
    },
    get: (runId, pid) => runs.get(runId)?.get(pid),
    clear(runId) {
      runs.delete(runId);
    },
  };
}
