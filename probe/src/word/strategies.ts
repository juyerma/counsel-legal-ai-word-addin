import { esc, occurrences, stripParagraphMark, type Op } from "../core/text";
import { has, type SyncMeter } from "./util";

/** Outcome of mapping one {start,end,insert} op onto Word ranges. */
export interface StrategyOutcome {
  applied: boolean;
  skipped?: string;
  notes: Record<string, unknown>;
}

export type Strategy = (p: Word.Paragraph, baseText: string, op: Op, meter: SyncMeter) => Promise<StrategyOutcome>;

/** Word's non-wildcard search treats ^ as an escape (e.g. ^p, ^t); ^^ is a literal caret. */
export function escapeSearch(s: string): string {
  return s.replace(/\^/g, "^^");
}

const SEARCH_LIMIT = 255;

/** (A) Token arithmetic on getTextRanges([" "]) — edits at token granularity. */
export const tokenStrategy: Strategy = async (p, baseText, op, meter) => {
  const ranges = p.getTextRanges([" "], false).load("items/text");
  await meter.sync();
  const raw = ranges.items.map((r) => r.text);
  const { tokens, stripped } = stripParagraphMark(raw);
  if (tokens.join("") !== baseText) {
    return { applied: false, skipped: "tokenMismatch", notes: { wordTokens: raw.map(esc), baseText: esc(baseText) } };
  }
  const lastIndex = tokens.length - 1;
  // When the mark shared the last token, that token's range still covers it: narrow the range to the token
  // text so an edit never replaces the mark and an "After" insert lands before it.
  const narrowLast = stripped && raw.length === tokens.length;
  const rangeAt = (i: number): Word.Range | undefined => {
    const r = ranges.items[i];
    if (!r || !narrowLast || i !== lastIndex) return r;
    const text = tokens[i] ?? "";
    return text.length > SEARCH_LIMIT ? undefined : r.search(escapeSearch(text), { matchCase: true }).getFirst();
  };
  const starts: number[] = [];
  let pos = 0;
  for (const t of tokens) {
    starts.push(pos);
    pos += t.length;
  }
  const endOf = (i: number) => (starts[i] ?? 0) + (tokens[i]?.length ?? 0);

  if (op.start === op.end) {
    const k = starts.indexOf(op.start);
    if (op.start === baseText.length || k >= 0) {
      if (op.start === baseText.length) {
        const last = rangeAt(lastIndex);
        if (last) last.insertText(op.insert, "After");
        else p.insertText(op.insert, "End");
      } else if (k === 0) rangeAt(0)?.insertText(op.insert, "Before");
      else rangeAt(k - 1)?.insertText(op.insert, "After");
      await meter.sync();
      return { applied: true, notes: { mode: "insertAtTokenBoundary", tokenIndex: k, paragraphMarkStripped: stripped } };
    }
  }
  const i = starts.findIndex((s, idx) => s <= op.start && op.start < endOf(idx));
  const j = op.end > op.start ? starts.findIndex((s, idx) => s < op.end && op.end <= endOf(idx)) : i;
  const first = rangeAt(i);
  const lastR = rangeAt(j);
  if (i < 0 || j < 0 || !first || !lastR) return { applied: false, skipped: "spanNotFound", notes: { i, j } };
  const prefix = baseText.slice(starts[i], op.start);
  const suffix = baseText.slice(op.end, endOf(j));
  const target = i === j ? first : first.expandTo(lastR);
  const newText = prefix + op.insert + suffix;
  if (newText === "") target.delete();
  else target.insertText(newText, "Replace");
  await meter.sync();
  return {
    applied: true,
    notes: {
      mode: "replaceTokenSpan",
      tokenSpan: [i, j],
      replaced: esc(baseText.slice(starts[i], endOf(j))),
      newText: esc(newText),
      paragraphMarkStripped: stripped,
    },
  };
};

/** (B) Search for the old text (k-th occurrence) or a unique anchor for insertions. */
export const searchStrategy: Strategy = async (p, baseText, op, meter) => {
  if (op.start === op.end) {
    let anchor: string | null = null;
    let where: "After" | "Before" = "After";
    for (let len = 1; len <= op.start; len++) {
      const s = baseText.slice(op.start - len, op.start);
      if (s.trim() !== "" && occurrences(baseText, s).length === 1) {
        anchor = s;
        break;
      }
    }
    if (!anchor) {
      for (let len = 1; op.start + len <= baseText.length; len++) {
        const s = baseText.slice(op.start, op.start + len);
        if (s.trim() !== "" && occurrences(baseText, s).length === 1) {
          anchor = s;
          where = "Before";
          break;
        }
      }
    }
    if (!anchor) return { applied: false, skipped: "noUniqueAnchor", notes: {} };
    if (anchor.length > SEARCH_LIMIT) return { applied: false, skipped: "searchTooLong", notes: { length: anchor.length } };
    const res = p.search(escapeSearch(anchor), { matchCase: true }).load("items/text");
    await meter.sync();
    const hit = res.items[0];
    if (res.items.length !== 1 || !hit) {
      return { applied: false, skipped: "anchorCountMismatch", notes: { anchor: esc(anchor), found: res.items.length } };
    }
    hit.insertText(op.insert, where);
    await meter.sync();
    return { applied: true, notes: { mode: "insertAtAnchor", anchor: esc(anchor), where } };
  }

  const old = baseText.slice(op.start, op.end);
  if (old.length > SEARCH_LIMIT) return { applied: false, skipped: "searchTooLong", notes: { length: old.length } };
  const occ = occurrences(baseText, old);
  const k = occ.indexOf(op.start) >= 0 ? occ.indexOf(op.start) : occ.filter((i) => i < op.start).length;
  const res = p.search(escapeSearch(old), { matchCase: true }).load("items/text");
  await meter.sync();
  const notes: Record<string, unknown> = { mode: "searchReplace", old: esc(old), occurrence: k, expectedCount: occ.length, foundCount: res.items.length };
  if (res.items.length !== occ.length) notes.countMismatch = true;
  const target = res.items[k];
  if (!target) return { applied: false, skipped: "occurrenceMissing", notes };
  if (op.insert === "") target.delete();
  else target.insertText(op.insert, "Replace");
  await meter.sync();
  return { applied: true, notes };
};

/** (C) Character positions: Range.start/end are settable in WordApiDesktop 1.4. */
export const positionStrategy: Strategy = async (p, baseText, op, meter) => {
  if (!has.desktop14()) return { applied: false, skipped: "WordApiDesktop 1.4 not supported", notes: {} };
  const whole = p.getRange("Whole").load("start,end,text");
  await meter.sync();
  const target = p.getRange("Start");
  // Move end first so start <= end holds after each assignment.
  target.end = whole.start + op.end;
  target.start = whole.start + op.start;
  target.load("start,end,text");
  await meter.sync();
  const old = baseText.slice(op.start, op.end);
  const notes: Record<string, unknown> = {
    paraStart: whole.start,
    paraEnd: whole.end,
    storyLenOfParagraph: whole.end - whole.start,
    wholeText: esc(whole.text),
    baseLength: baseText.length,
    requested: [whole.start + op.start, whole.start + op.end],
    got: [target.start, target.end],
    gotText: esc(target.text),
    expectedOld: esc(old),
  };
  if (target.start !== whole.start + op.start || target.end !== whole.start + op.end) {
    return { applied: false, skipped: "positionNotApplied", notes };
  }
  if (target.text !== old) return { applied: false, skipped: "offsetDrift", notes };
  if (op.insert === "") target.delete();
  else if (old === "") target.insertText(op.insert, "Start");
  else target.insertText(op.insert, "Replace");
  await meter.sync();
  return { applied: true, notes };
};

export const STRATEGIES: Record<"A" | "B" | "C", { name: string; fn: Strategy }> = {
  A: { name: "token arithmetic", fn: tokenStrategy },
  B: { name: "search-based", fn: searchStrategy },
  C: { name: "character positions (WordApiDesktop 1.4)", fn: positionStrategy },
};
