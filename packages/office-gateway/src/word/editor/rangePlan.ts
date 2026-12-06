import { applyOps, tokenize, type TextOp, type Token } from "@counsel/shared";
import { escapeWordSearch, WORD_SEARCH_MAX } from "../searchEscape";
import { findMatches } from "../snippet";

/**
 * A text op as Word range work. `search` is raw paragraph text (escape it with `escapeWordSearch`) and `nth` is the
 * 0-based index of the target among Word's left-to-right, non-overlapping, case-sensitive matches in the paragraph.
 */
export type RangeOp =
  | { kind: "replace"; search: string; nth: number; insert: string }
  | { kind: "insertAfter"; search: string; nth: number; insert: string }
  | { kind: "insertAtStart"; insert: string };

type Span = { start: number; end: number; members: number[] };

// Word's search can't match these literally (probe).
const UNSEARCHABLE = /[\t\n\v\f\r\u0085\u2028\u2029]/;
const WHITESPACE_ONLY = /^\s+$/u;
const NBSP = "\u00a0";

/**
 * Plans `ops` (sorted, disjoint, against `live`) as searches Word can run in the paragraph. An op deleting only
 * whitespace or any NBSP is widened to the nearest word before it (or after it, if none precedes) and a pure
 * insertion anchors on the nearest word before it, so no search is whitespace alone. Ops whose searches would
 * overlap are planned as one. Returns `undefined` when an op doesn't fit `live` or a search can't be run:
 * longer than Word's limit once escaped, holding a tab or line break, or not one of Word's matches.
 */
export function planRangeOps(live: string, ops: TextOp[]): RangeOp[] | undefined {
  const sorted = [...ops].sort((x, y) => x.start - y.start || x.end - y.end);
  if (!fits(live, sorted)) return undefined;
  const words = tokenize(live).filter((token) => token.word);
  const spans: Span[] = [];
  for (const [index, op] of sorted.entries()) {
    const span = footprint(words, live, op);
    if (span === undefined) return undefined;
    spans.push({ ...span, members: [index] });
  }
  spans.sort((x, y) => x.start - y.start || x.end - y.end);

  const merged: Span[] = [];
  for (const span of spans) {
    const last = merged.at(-1);
    if (last !== undefined && (span.start < last.end || (span.start === last.start && span.end === last.end))) {
      last.end = Math.max(last.end, span.end);
      last.members.push(...span.members);
    } else {
      merged.push(span);
    }
  }

  const planned: RangeOp[] = [];
  for (const span of merged) {
    const members = span.members.sort((x, y) => x - y).flatMap((index) => sorted[index] ?? []);
    const rangeOp = plan(live, span, members);
    if (rangeOp === undefined) return undefined;
    planned.push(rangeOp);
  }
  return planned;
}

function fits(live: string, sorted: TextOp[]): boolean {
  let cursor = 0;
  for (const op of sorted) {
    if (op.start < cursor || op.end < op.start || op.end > live.length) return false;
    cursor = op.end;
  }
  return true;
}

/** The text an op's search covers: the op itself, or widened to the nearest word. */
function footprint(words: Token[], live: string, op: TextOp): { start: number; end: number } | undefined {
  if (op.start === op.end) {
    if (op.start === 0) return { start: 0, end: 0 };
  } else {
    const deleted = live.slice(op.start, op.end);
    if (!WHITESPACE_ONLY.test(deleted) && !deleted.includes(NBSP)) return { start: op.start, end: op.end };
  }
  let before: Token | undefined;
  for (const word of words) {
    if (word.start >= op.start) break;
    before = word;
  }
  if (before !== undefined) return { start: before.start, end: op.end };
  const after = words.find((word) => word.end > op.end);
  return after === undefined ? undefined : { start: op.start, end: after.end };
}

function plan(live: string, span: Span, ops: TextOp[]): RangeOp | undefined {
  const search = live.slice(span.start, span.end);
  const insert = applyOps(
    search,
    ops.map((op) => ({ ...op, start: op.start - span.start, end: op.end - span.start })),
  );
  if (search === "") return { kind: "insertAtStart", insert };
  if (UNSEARCHABLE.test(search) || escapeWordSearch(search).length > WORD_SEARCH_MAX) return undefined;
  // Word's search treats NBSP and a space alike, so count matches as it does.
  const nth = findMatches(live.replaceAll(NBSP, " "), search.replaceAll(NBSP, " "), true).findIndex(
    (match) => match.index === span.start,
  );
  if (nth === -1) return undefined;
  return ops.every((op) => op.start === span.end && op.end === span.end)
    ? { kind: "insertAfter", search, nth, insert: insert.slice(search.length) }
    : { kind: "replace", search, nth, insert };
}
