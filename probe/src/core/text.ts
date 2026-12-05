/** Shows every char outside printable ASCII as \uXXXX so NBSP, tabs, \u000b, field chars are visible. */
export function esc(s: string): string {
  let out = "";
  for (const ch of s) {
    const cp = ch.codePointAt(0) ?? 0;
    if (cp >= 0x20 && cp <= 0x7e && ch !== "\\") out += ch;
    else if (ch === "\\") out += "\\\\";
    else if (cp > 0xffff) out += `\\u{${cp.toString(16).toUpperCase()}}`;
    else out += `\\u${cp.toString(16).toUpperCase().padStart(4, "0")}`;
  }
  return out;
}

/** Raw string plus its escaped form, as recorded for synthetic fixture text. */
export function textRecord(s: string | null | undefined): { text: string; esc: string; length: number } | null {
  if (s === null || s === undefined) return null;
  return { text: s, esc: esc(s), length: s.length };
}

/** Our tokenizer: runs of spaces, or non-space runs with their trailing spaces. */
export function tokenize(text: string): string[] {
  return text.match(/ +|[^ ]+ */g) ?? [];
}

/** getTextRanges puts the paragraph mark (\r) on the last token; drop it so the tokens join to Paragraph.text. */
export function stripParagraphMark(tokens: string[]): { tokens: string[]; stripped: boolean } {
  const last = tokens.at(-1);
  if (last === undefined || !last.endsWith("\r")) return { tokens, stripped: false };
  const rest = tokens.slice(0, -1);
  const trimmed = last.slice(0, -1);
  return { tokens: trimmed ? [...rest, trimmed] : rest, stripped: true };
}

export interface TokenDiff {
  countEqual: boolean;
  allEqual: boolean;
  wordCount: number;
  oursCount: number;
  mismatches: Array<{ i: number; word: string | null; ours: string | null }>;
}

export function diffTokens(word: string[], ours: string[], limit = 12): TokenDiff {
  const mismatches: TokenDiff["mismatches"] = [];
  const n = Math.max(word.length, ours.length);
  for (let i = 0; i < n && mismatches.length < limit; i++) {
    const w = word[i];
    const o = ours[i];
    if (w !== o) mismatches.push({ i, word: w === undefined ? null : esc(w), ours: o === undefined ? null : esc(o) });
  }
  return {
    countEqual: word.length === ours.length,
    allEqual: word.length === ours.length && mismatches.length === 0,
    wordCount: word.length,
    oursCount: ours.length,
    mismatches,
  };
}

/** Non-overlapping occurrence positions, matching how Word's search walks a range. */
export function occurrences(haystack: string, needle: string): number[] {
  const out: number[] = [];
  if (!needle) return out;
  let pos = 0;
  for (;;) {
    const idx = haystack.indexOf(needle, pos);
    if (idx < 0) break;
    out.push(idx);
    pos = idx + needle.length;
  }
  return out;
}

export interface Op {
  start: number;
  end: number;
  insert: string;
}

export function applyOp(text: string, op: Op): string {
  return text.slice(0, op.start) + op.insert + text.slice(op.end);
}

export function stats(values: number[]): { n: number; min: number; p50: number; p95: number; max: number; mean: number } | null {
  if (!values.length) return null;
  const sorted = [...values].sort((a, b) => a - b);
  const pick = (q: number) => sorted[Math.min(sorted.length - 1, Math.floor(q * sorted.length))] ?? 0;
  const r = (n: number) => Math.round(n * 10) / 10;
  return {
    n: sorted.length,
    min: r(sorted[0] ?? 0),
    p50: r(pick(0.5)),
    p95: r(pick(0.95)),
    max: r(sorted[sorted.length - 1] ?? 0),
    mean: r(sorted.reduce((a, b) => a + b, 0) / sorted.length),
  };
}
