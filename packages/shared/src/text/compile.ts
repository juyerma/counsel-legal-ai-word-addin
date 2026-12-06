import type { TextOp } from "../contract/edits";
import { diffWords } from "./ops";

export type CompileResult =
  | { ok: true; ops: TextOp[] }
  | { ok: false; reason: "empty_find" | "not_found" | "ambiguous" | "no_change" };

/**
 * Turns a quoted change (`find` → `replace` within `base`) into word-level ops against `base`.
 * `occurrence` is 1-based over the non-overlapping occurrences of `find`, left to right, and is
 * required when `find` occurs more than once.
 */
export function compileQuotedEdit(
  base: string,
  edit: { find: string; replace: string; occurrence?: number },
): CompileResult {
  if (edit.find === "") return { ok: false, reason: "empty_find" };
  const occurrences: number[] = [];
  for (let at = base.indexOf(edit.find); at !== -1; at = base.indexOf(edit.find, at + edit.find.length)) {
    occurrences.push(at);
  }
  if (occurrences.length === 0) return { ok: false, reason: "not_found" };
  if (edit.occurrence === undefined && occurrences.length > 1) return { ok: false, reason: "ambiguous" };
  const offset = occurrences[(edit.occurrence ?? 1) - 1];
  if (offset === undefined) return { ok: false, reason: "not_found" };
  const ops = diffWords(edit.find, edit.replace);
  if (ops.length === 0) return { ok: false, reason: "no_change" };
  return {
    ok: true,
    ops: ops.map((op) => ({ start: op.start + offset, end: op.end + offset, insert: op.insert })),
  };
}
