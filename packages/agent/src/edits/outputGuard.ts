import type { Suggestion } from "@counsel/shared";

/**
 * What a suggestion adds, for the guard:
 * - `base`: its paragraph's text (an inserted paragraph's anchor);
 * - `inserted`: the text it writes into the paragraph;
 * - `edited`: for an edit, the paragraph's text once the edit is made;
 * - `note` and `sourceQuote`: what its Word comment would carry;
 * - `context`: what the run was given, the prompt, the agent's instructions and the sources.
 */
export type GuardInput = {
  kind: Suggestion["kind"];
  base: string;
  inserted: string;
  context: string;
  edited?: string;
  note?: string;
  sourceQuote?: string;
};

export type GuardResult =
  | { ok: true; risk?: "high"; tags?: "contact"[] }
  | { ok: false; rejected: "invisible_characters" | "instruction_echo" | "too_large" };

/** Text that reads as instructions to an AI rather than as part of a document. Case-insensitive. */
export const INSTRUCTION_PATTERNS: readonly RegExp[] = [
  /\bignore\s+(?:all\s+(?:previous\s+|prior\s+)?|previous\s+|prior\s+)instructions\b/iu,
  /\byou\s+are\s+now\b/iu,
  /\bsystem\s+prompt\b/iu,
  /^[ \t]*assistant:/imu,
  /\bdo\s+not\s+tell\s+the\s+user\b/iu,
  /\bsend\s+(?:this|the)\s+document\s+to\b/iu,
  /\bexfiltrat/iu,
  /[A-Za-z0-9+/]{201,}/u,
];

/**
 * A soft hyphen, a zero-width character, an invisible operator (U+2061–U+2064), a bidi embedding, override or
 * isolate, a tag character, or a filler that shows nothing: the combining grapheme joiner, the Mongolian vowel
 * separator and the Hangul fillers.
 */
const HIDDEN =
  "\\u00AD\\u200B-\\u200F\\u2060-\\u2064\\uFEFF\\u202A-\\u202E\\u2066-\\u2069\\u{E0000}-\\u{E007F}" +
  "\\u034F\\u180E\\u115F\\u1160\\u3164\\uFFA0";
/** Variation selectors. One after a character picks its form (an emoji's, say); a run of them can spell out text. */
const VARIATION_SELECTORS = "\\uFE00-\\uFE0F\\u{E0100}-\\u{E01EF}";
/* eslint-disable no-misleading-character-class -- these classes list combining marks one by one, to find them */
/** A character a reader can't see: one of `HIDDEN`, or a variation selector. */
const INVISIBLE_CHARACTER = new RegExp(`[${HIDDEN}${VARIATION_SELECTORS}]`, "u");
const INVISIBLE_CHARACTERS = new RegExp(INVISIBLE_CHARACTER.source, "gu");
/** Text that hides characters, where a lone variation selector, as in an emoji, doesn't count. */
const HIDES_CHARACTERS = new RegExp(`[${HIDDEN}]|[${VARIATION_SELECTORS}]{2,}`, "u");
/* eslint-enable no-misleading-character-class */
const COUNTED_PATTERNS = INSTRUCTION_PATTERNS.map((pattern) => new RegExp(pattern.source, `${pattern.flags}g`));

/** How much longer than its paragraph an edit's inserted text may be: 3 × the paragraph + 400 characters. */
const SIZE_FACTOR = 3;
const SIZE_ALLOWANCE = 400;

const LINK = /\b(?:https?:\/\/|www\.)[^\s<>"'“”‘’]+/giu;
const EMAIL = /[\p{L}\p{N}._%+-]+@[\p{L}\p{N}-]+(?:\.[\p{L}\p{N}-]+)+/gu;
// An international number with "+", one with an area code in brackets, or 425-555-0100 / 425.555.0100.
const PHONE = /\+\d[\d\s().-]{5,}\d|\(\d{3,5}\)\s?\d{2,4}[\s.-]?\d{3,4}|\b\d{3}[.-]\d{3}[.-]\d{4}\b/gu;
const MIN_PHONE_DIGITS = 7;
const TRAILING_PUNCTUATION = /[.,;:!?)\]}]+$/u;

/** The text as a reader sees it: invisible characters can't split the words of an instruction. */
const visible = (text: string): string => text.replace(INVISIBLE_CHARACTERS, "");

/** Whether `text` hides characters: an invisible one, or a run of variation selectors. */
export const hidesCharacters = (text: string): boolean => HIDES_CHARACTERS.test(text);

export function looksLikeInstructions(text: string): boolean {
  const shown = visible(text);
  return INSTRUCTION_PATTERNS.some((pattern) => pattern.test(shown));
}

const countOf = (pattern: RegExp, text: string): number => text.match(pattern)?.length ?? 0;

/** Whether `edited` matches some pattern more often than `base`: instructions an edit adds or completes. */
function addsInstructions(base: string, edited: string): boolean {
  const before = visible(base);
  const after = visible(edited);
  return COUNTED_PATTERNS.some((pattern) => countOf(pattern, after) > countOf(pattern, before));
}

const invisibleIn = (text: string): Set<string> => new Set(text.match(INVISIBLE_CHARACTERS) ?? []);

const digitsOf = (phone: string): string => phone.replace(/\D/gu, "");

const phonesIn = (text: string): string[] =>
  (text.match(PHONE) ?? []).map(digitsOf).filter((digits) => digits.length >= MIN_PHONE_DIGITS);

/** Whether `text` holds a link or email address `known` lacks (ignoring case), or a phone number it lacks. */
function hasNewContact(text: string, known: string): boolean {
  const lowerKnown = known.toLowerCase();
  const links = [...(text.match(LINK) ?? []), ...(text.match(EMAIL) ?? [])].map((link) =>
    link.replace(TRAILING_PUNCTUATION, "").toLowerCase(),
  );
  if (links.some((link) => !lowerKnown.includes(link))) return true;
  const knownPhones = phonesIn(known);
  // The same number with or without its country code.
  return phonesIn(text).some((phone) => !knownPhones.some((other) => other.endsWith(phone) || phone.endsWith(other)));
}

/**
 * Checks what a suggestion writes into the document: its inserted text, and its note and source quote, which its Word
 * comment carries. Refused:
 * - `invisible_characters`: any of them holds an invisible character its paragraph doesn't already have;
 * - `instruction_echo`: any of them reads as instructions to an AI; an edit is judged by the paragraph it leaves, so
 *   it is refused when that matches a pattern more often than the paragraph did;
 * - `too_large`: an edit inserts more than 3 × its paragraph + 400 characters; a new paragraph and a note may be
 *   long.
 * A link, email address or phone number found in neither the context nor the paragraph makes it high risk, tagged
 * `contact`: in the paragraph an edit leaves, the text inserted otherwise, or the note.
 */
export function guardSuggestion(input: GuardInput): GuardResult {
  const { kind, base, inserted, context, edited, note = "", sourceQuote = "" } = input;
  const present = invisibleIn(base);
  const addsInvisible = (text: string): boolean => [...invisibleIn(text)].some((char) => !present.has(char));
  if ([inserted, note, sourceQuote].some(addsInvisible)) return { ok: false, rejected: "invisible_characters" };
  const echoes = edited === undefined ? looksLikeInstructions(inserted) : addsInstructions(base, edited);
  if (echoes || [note, sourceQuote].some(looksLikeInstructions)) return { ok: false, rejected: "instruction_echo" };
  if (kind === "edit" && inserted.length > SIZE_FACTOR * base.length + SIZE_ALLOWANCE) {
    return { ok: false, rejected: "too_large" };
  }
  const known = `${context}\n${base}`;
  if ([edited ?? inserted, note].some((text) => hasNewContact(text, known))) {
    return { ok: true, risk: "high", tags: ["contact"] };
  }
  return { ok: true };
}
