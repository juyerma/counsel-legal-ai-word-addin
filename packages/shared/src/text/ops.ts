import type { TextOp } from "../contract/edits";
import { tokenize } from "./tokens";

/**
 * Minimal word-level ops turning `a` into `b`: sorted, disjoint, offsets into `a`. Each maximal run
 * of tokens outside the longest common token subsequence becomes one op.
 */
export function diffWords(a: string, b: string): TextOp[] {
  const tokensA = tokenize(a);
  const tokensB = tokenize(b);
  const textsA = tokensA.map((t) => t.text);
  const textsB = tokensB.map((t) => t.text);
  const n = textsA.length;
  const m = textsB.length;
  const width = m + 1;
  // lcs[i * width + j] is the LCS length of textsA[i..] and textsB[j..].
  const lcs = new Uint32Array((n + 1) * width);
  const lcsAt = (i: number, j: number): number => lcs[i * width + j] ?? 0;
  for (let i = n - 1; i >= 0; i--) {
    for (let j = m - 1; j >= 0; j--) {
      lcs[i * width + j] =
        textsA[i] === textsB[j] ? lcsAt(i + 1, j + 1) + 1 : Math.max(lcsAt(i + 1, j), lcsAt(i, j + 1));
    }
  }

  const offsetA = (i: number): number => tokensA[i]?.start ?? a.length;
  const offsetB = (j: number): number => tokensB[j]?.start ?? b.length;
  const matches = (i: number, j: number): boolean => i < n && j < m && textsA[i] === textsB[j];
  const ops: TextOp[] = [];
  let i = 0;
  let j = 0;
  while (i < n || j < m) {
    if (matches(i, j)) {
      i++;
      j++;
      continue;
    }
    const runA = i;
    const runB = j;
    while ((i < n || j < m) && !matches(i, j)) {
      if (j >= m || (i < n && lcsAt(i + 1, j) >= lcsAt(i, j + 1))) i++;
      else j++;
    }
    ops.push({ start: offsetA(runA), end: offsetA(i), insert: b.slice(offsetB(runB), offsetB(j)) });
  }
  return ops;
}

/** Applies sorted, disjoint `ops` to `text`; throws a RangeError if they are not. */
export function applyOps(text: string, ops: TextOp[]): string {
  let result = "";
  let cursor = 0;
  for (const op of ops) {
    if (op.start < cursor || op.end < op.start || op.end > text.length) {
      throw new RangeError(`op ${op.start}–${op.end} is out of order or out of range`);
    }
    result += text.slice(cursor, op.start) + op.insert;
    cursor = op.end;
  }
  return result + text.slice(cursor);
}

/** Ops against `applyOps(base, ops)` that restore `base`. */
export function invertOps(base: string, ops: TextOp[]): TextOp[] {
  let shift = 0;
  return ops.map((op) => {
    const start = op.start + shift;
    shift += op.insert.length - (op.end - op.start);
    return { start, end: start + op.insert.length, insert: base.slice(op.start, op.end) };
  });
}
