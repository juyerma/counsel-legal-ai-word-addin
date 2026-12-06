import type { TextOp } from "../contract/edits";
import { tokenize } from "./tokens";

const CONTEXT_LENGTH = 20;

/**
 * Moves `ops` (against `base`) onto `live`, where the lawyer's change is the single region between
 * the longest common prefix and suffix of the two texts. Ops ending at least `margin` characters
 * before that region keep their offsets, ops starting at least `margin` after it shift by the
 * length change, and any other op conflicts.
 */
export function rebaseOps(
  base: string,
  live: string,
  ops: TextOp[],
  margin = 1,
): { ok: true; ops: TextOp[] } | { ok: false } {
  if (base === live) return { ok: true, ops };
  const limit = Math.min(base.length, live.length);
  let prefix = 0;
  while (prefix < limit && base.charCodeAt(prefix) === live.charCodeAt(prefix)) prefix++;
  let suffix = 0;
  while (
    suffix < limit - prefix &&
    base.charCodeAt(base.length - 1 - suffix) === live.charCodeAt(live.length - 1 - suffix)
  ) {
    suffix++;
  }
  const changeStart = prefix;
  const changeEnd = base.length - suffix;
  const shift = live.length - base.length;
  const rebased: TextOp[] = [];
  for (const op of ops) {
    if (op.end <= changeStart - margin) rebased.push(op);
    else if (op.start >= changeEnd + margin) rebased.push({ ...op, start: op.start + shift, end: op.end + shift });
    else return { ok: false };
  }
  return { ok: true, ops: rebased };
}

/**
 * Finds each op's text again in rewritten `live` text: first with up to 20 characters of `base`
 * context on each side, which must match exactly once; then by the deleted text alone, which must
 * contain a word and match exactly once on whole tokens of `live`. Returns the ops against `live`,
 * sorted, or `undefined` if any op can't be found or the results overlap.
 */
export function reanchorOps(base: string, live: string, ops: TextOp[]): TextOp[] | undefined {
  const anchored: TextOp[] = [];
  for (const op of ops) {
    const start = locate(base, live, op);
    if (start === undefined) return undefined;
    anchored.push({ start, end: start + (op.end - op.start), insert: op.insert });
  }
  anchored.sort((x, y) => x.start - y.start);
  for (let k = 1; k < anchored.length; k++) {
    const previous = anchored[k - 1];
    const current = anchored[k];
    if (previous === undefined || current === undefined || current.start < previous.end) return undefined;
  }
  return anchored;
}

function locate(base: string, live: string, op: TextOp): number | undefined {
  const deleted = base.slice(op.start, op.end);
  const left = base.slice(Math.max(0, op.start - CONTEXT_LENGTH), op.start);
  const right = base.slice(op.end, op.end + CONTEXT_LENGTH);
  const withContext = uniqueIndexOf(live, left + deleted + right);
  if (withContext !== undefined) return withContext + left.length;
  return uniqueWholeTokenIndexOf(live, deleted);
}

/** Index of `needle` in `haystack` if it occurs exactly once (counting overlapping matches). */
function uniqueIndexOf(haystack: string, needle: string): number | undefined {
  const first = haystack.indexOf(needle);
  return first !== -1 && first === haystack.lastIndexOf(needle) ? first : undefined;
}

/**
 * Index of the only match of `needle` in `haystack` that starts and ends on token boundaries, or
 * `undefined` if there isn't exactly one. A needle without a word token is too weak to search for.
 */
function uniqueWholeTokenIndexOf(haystack: string, needle: string): number | undefined {
  if (!tokenize(needle).some((token) => token.word)) return undefined;
  const boundaries = new Set([0, ...tokenize(haystack).map((token) => token.end)]);
  let found: number | undefined;
  for (let at = haystack.indexOf(needle); at !== -1; at = haystack.indexOf(needle, at + 1)) {
    if (!boundaries.has(at) || !boundaries.has(at + needle.length)) continue;
    if (found !== undefined) return undefined;
    found = at;
  }
  return found;
}
