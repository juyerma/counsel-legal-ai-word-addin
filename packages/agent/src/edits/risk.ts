import { applyOps, tokenize, type EditRisk, type RiskTag, type TextOp } from "@counsel/shared";

interface Span {
  start: number;
  end: number;
  text: string;
}

interface NumberSpan extends Span {
  value: number;
}

interface NumberWord {
  kind: "unit" | "tens" | "scale";
  value: number;
}

const UNITS =
  "zero one two three four five six seven eight nine ten eleven twelve thirteen fourteen fifteen sixteen " +
  "seventeen eighteen nineteen";
const TENS = "twenty thirty forty fifty sixty seventy eighty ninety";
const SCALES: [string, number][] = [
  ["hundred", 100],
  ["thousand", 1e3],
  ["million", 1e6],
  ["billion", 1e9],
];

const NUMBER_WORDS = new Map<string, NumberWord>([
  ...UNITS.split(" ").map((word, value): [string, NumberWord] => [word, { kind: "unit", value }]),
  ...TENS.split(" ").map((word, index): [string, NumberWord] => [word, { kind: "tens", value: 20 + index * 10 }]),
  ...SCALES.map(([word, value]): [string, NumberWord] => [word, { kind: "scale", value }]),
]);

const NUMBER_WORD = new RegExp(`\\b(?:${[...NUMBER_WORDS.keys()].join("|")})\\b`, "iu");
// A digit run (with `,` thousands separators and decimals) and any scale words after it: "$2.5 million".
const DIGIT_RUN = new RegExp(
  `(?:\\d{1,3}(?:,\\d{3})+|\\d+)(?:\\.\\d+)?(?:\\s+(?:${SCALES.map(([word]) => word).join("|")})\\b)*`,
  "giu",
);
const CURRENCY = /[$€£]/gu;
const LETTERS = /\p{L}+/gu;
const JOINER = /^[\s-]+$/u;
const SPACE = /^\s+$/u;

// In the document, month names count only capitalised, so the modal "may" isn't a date; the context is read
// case-insensitively.
const MONTH = "(?:January|February|March|April|May|June|July|August|September|October|November|December)";
const DAY = "\\d{1,2}(?:st|nd|rd|th)?";
const YEAR = "(?:,?\\s+\\d{4})?";
const DATE_SOURCE = [
  `\\b${DAY}\\s+(?:of\\s+)?${MONTH}${YEAR}\\b`,
  `\\b${MONTH}\\s+${DAY}${YEAR}\\b`,
  `\\b${MONTH}${YEAR}\\b`,
  "\\b\\d{1,2}/\\d{1,2}/(?:\\d{4}|\\d{2})\\b",
  "\\b\\d{4}-\\d{2}-\\d{2}\\b",
].join("|");
const DATE = new RegExp(DATE_SOURCE, "gu");
const CONTEXT_DATE = new RegExp(DATE_SOURCE, "giu");

const DELETION_WORDS = 10;

const spansOf = (text: string, pattern: RegExp): Span[] =>
  Array.from(text.matchAll(pattern), (match) => ({
    start: match.index,
    end: match.index + match[0].length,
    text: match[0],
  }));

/** Whether `next` continues a number phrase after `previous`, as in "forty-five" or "two hundred thousand". */
function continues(previous: NumberWord, next: NumberWord): boolean {
  if (next.kind === "scale") return previous.kind !== "scale" || (previous.value === 100 && next.value > 100);
  if (previous.kind === "tens") return next.kind === "unit" && next.value > 0 && next.value < 10;
  return previous.kind === "scale";
}

function phraseValue(words: NumberWord[]): number {
  let total = 0;
  let current = 0;
  for (const word of words) {
    if (word.kind !== "scale") current += word.value;
    else if (word.value === 100) current = (current || 1) * 100;
    else {
      total += (current || 1) * word.value;
      current = 0;
    }
  }
  return total + current;
}

/** Number-word phrases: "twelve" → 12, "forty-five" → 45, "one hundred and ten" → 110. */
function numberWordSpans(text: string): NumberSpan[] {
  const words = spansOf(text, LETTERS).map((span) => ({
    ...span,
    number: NUMBER_WORDS.get(span.text.toLowerCase()),
  }));
  const spans: NumberSpan[] = [];
  let i = 0;
  while (i < words.length) {
    const first = words[i];
    i += 1;
    if (first?.number === undefined) continue;
    const phrase = [first.number];
    let last = { end: first.end, number: first.number };
    for (;;) {
      const next = words[i];
      if (next === undefined) break;
      const gap = text.slice(last.end, next.start);
      if (next.number !== undefined && JOINER.test(gap) && continues(last.number, next.number)) {
        phrase.push(next.number);
        last = { end: next.end, number: next.number };
        i += 1;
        continue;
      }
      // "and" joins only after a scale word: "one hundred and ten".
      const after = words[i + 1];
      if (
        next.text.toLowerCase() === "and" &&
        last.number.kind === "scale" &&
        after?.number !== undefined &&
        after.number.kind !== "scale" &&
        SPACE.test(gap) &&
        SPACE.test(text.slice(next.end, after.start))
      ) {
        phrase.push(after.number);
        last = { end: after.end, number: after.number };
        i += 2;
        continue;
      }
      break;
    }
    const { start } = first;
    spans.push({ start, end: last.end, text: text.slice(start, last.end), value: phraseValue(phrase) });
  }
  return spans;
}

const SCALE_VALUES = new Map(SCALES);

/** "2.5 million" → 2,500,000; rounded to 15 significant digits, so 1.1 million equals 1,100,000. */
function digitValue(text: string): number {
  const [digits = "", ...scales] = text.split(/\s+/u);
  const multiplier = scales.reduce((total, scale) => total * (SCALE_VALUES.get(scale.toLowerCase()) ?? 1), 1);
  return Number((Number(digits.replaceAll(",", "")) * multiplier).toPrecision(15));
}

const within = (inner: Span, outer: Span): boolean => outer.start <= inner.start && inner.end <= outer.end;

/** Digit runs (with any scale words after them) and number-word phrases, except those inside a date. */
function numberSpans(text: string, dates: Span[]): NumberSpan[] {
  const digits = spansOf(text, DIGIT_RUN).map((span) => ({ ...span, value: digitValue(span.text) }));
  // A scale word after a digit run is part of it, not a number of its own.
  const words = numberWordSpans(text).filter((word) => !digits.some((digit) => within(word, digit)));
  return [...digits, ...words].filter((number) => !dates.some((date) => within(number, date)));
}

/** An empty range (nothing deleted, or nothing inserted) overlaps a span only when it falls strictly inside it. */
function overlaps(span: Span, start: number, end: number): boolean {
  return start === end ? span.start < start && start < span.end : span.start < end && start < span.end;
}

const normalise = (text: string): string => text.toLowerCase().replace(/\s+/gu, " ");

const touchesAmount = (text: string): boolean => /\d|[$€£]/u.test(text) || NUMBER_WORD.test(text);

/**
 * Tags what an edit changes. `context` is what backs the edit (its source quote, or the prompt, the agent's
 * instructions and the sources): numbers compare by value and dates as whole dates against it, so a change it
 * backs isn't tagged.
 * - `amount`: an op's deleted or inserted text has a digit, a currency symbol or a number word, and a number (or
 *   currency symbol) the edit leaves isn't in the context, or it removes one and leaves none.
 * - `date`: an op touches a date, and a date the edit leaves isn't one of the context's dates (compared without
 *   case and spacing), or it removes one and leaves none.
 * - `deletion`: an op inserts nothing and deletes at least 10 words.
 * `risk` is high with `deletion`, medium with `amount` or `date`, low otherwise.
 */
export function classifyRisk(input: { base: string; ops: TextOp[]; context: string }): {
  risk: EditRisk;
  tags: RiskTag[];
} {
  const { base, ops, context } = input;
  const edited = applyOps(base, ops);
  const baseDates = spansOf(base, DATE);
  const editedDates = spansOf(edited, DATE);
  const baseNumbers = numberSpans(base, baseDates);
  const editedNumbers = numberSpans(edited, editedDates);
  const contextDates = spansOf(context, CONTEXT_DATE);
  const contextValues = new Set(numberSpans(context, contextDates).map((number) => number.value));
  const contextDateTexts = new Set(contextDates.map((date) => normalise(date.text)));

  const tags = new Set<RiskTag>();
  let shift = 0;
  for (const op of ops) {
    const deleted = base.slice(op.start, op.end);
    // The op's inserted text in `edited`.
    const start = op.start + shift;
    const end = start + op.insert.length;
    shift += op.insert.length - deleted.length;

    if (touchesAmount(deleted) || touchesAmount(op.insert)) {
      const left = editedNumbers.filter((number) => overlaps(number, start, end));
      const removed = baseNumbers.filter((number) => overlaps(number, op.start, op.end));
      const leftSymbols = op.insert.match(CURRENCY) ?? [];
      const removedSymbols = deleted.match(CURRENCY) ?? [];
      if (
        left.some((number) => !contextValues.has(number.value)) ||
        (removed.length > 0 && left.length === 0) ||
        leftSymbols.some((symbol) => !context.includes(symbol)) ||
        (removedSymbols.length > 0 && leftSymbols.length === 0)
      ) {
        tags.add("amount");
      }
    }

    const leftDates = editedDates.filter((date) => overlaps(date, start, end));
    const removedDates = baseDates.filter((date) => overlaps(date, op.start, op.end));
    if (
      leftDates.some((date) => !contextDateTexts.has(normalise(date.text))) ||
      (removedDates.length > 0 && leftDates.length === 0)
    ) {
      tags.add("date");
    }

    if (op.insert === "" && tokenize(deleted).filter((token) => token.word).length >= DELETION_WORDS) {
      tags.add("deletion");
    }
  }

  const ordered = (["amount", "date", "deletion"] as const).filter((tag) => tags.has(tag));
  const risk: EditRisk = tags.has("deletion") ? "high" : ordered.length > 0 ? "medium" : "low";
  return { risk, tags: ordered };
}
