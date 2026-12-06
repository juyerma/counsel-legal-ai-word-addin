import { hashText, reanchorOps, rebaseOps, type TextOp } from "@counsel/shared";

/** How an edit follows a paragraph the lawyer changed since the read: by offsets (`rebase`) or by its text (`reanchor`). */
export type ApplyMode = "rebase" | "reanchor";

/**
 * The ops to write against `live`: unchanged when it still hashes like `baseText`, otherwise moved onto it by
 * `rebaseOps` or `reanchorOps` per `mode`. A conflict when they can't be moved.
 */
export function decideOps(input: {
  baseText: string;
  live: string;
  ops: TextOp[];
  mode: ApplyMode;
}): { kind: "ops"; ops: TextOp[] } | { kind: "conflict" } {
  const { baseText, live, ops, mode } = input;
  if (hashText(live) === hashText(baseText)) return { kind: "ops", ops };
  if (mode === "rebase") {
    const rebased = rebaseOps(baseText, live, ops);
    return rebased.ok ? { kind: "ops", ops: rebased.ops } : { kind: "conflict" };
  }
  const reanchored = reanchorOps(baseText, live, ops);
  return reanchored === undefined ? { kind: "conflict" } : { kind: "ops", ops: reanchored };
}

/** A flag can still be placed while its quote is in the live paragraph text. */
export function decideFlag(live: string, quote: string): "ok" | "conflict" {
  return live.includes(quote) ? "ok" : "conflict";
}
