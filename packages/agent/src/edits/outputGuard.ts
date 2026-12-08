import type { Suggestion } from "@counsel/shared";

/**
 * What a suggestion adds, for the guard. `base` is its paragraph's text (an inserted paragraph's anchor), `inserted`
 * the text it writes into the paragraph, `note` the text its Word comment would carry, and `context` what the run was
 * given: the prompt, the agent's instructions and the sources.
 */
export type GuardInput = { kind: Suggestion["kind"]; base: string; inserted: string; context: string; note?: string };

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

/** A zero-width character, a bidi embedding, override or isolate, or a tag character. */
export const INVISIBLE_CHARACTER = /[\u200B-\u200F\u2060\uFEFF\u202A-\u202E\u2066-\u2069\u{E0000}-\u{E007F}]/u;
const INVISIBLE_CHARACTERS = new RegExp(INVISIBLE_CHARACTER.source, "gu");

/** How much longer than its paragraph an edit's inserted text may be: 3 × the paragraph + 400 characters. */
const SIZE_FACTOR = 3;
const SIZE_ALLOWANCE = 400;

const LINK = /\b(?:https?:\/\/|www\.)[^\s<>"'“”‘’]+/giu;
const EMAIL = /[\p{L}\p{N}._%+-]+@[\p{L}\p{N}-]+(?:\.[\p{L}\p{N}-]+)+/gu;
// An international number with "+", one with an area code in brackets, or 425-555-0100 / 425.555.0100.
const PHONE = /\+\d[\d\s().-]{5,}\d|\(\d{3,5}\)\s?\d{2,4}[\s.-]?\d{3,4}|\b\d{3}[.-]\d{3}[.-]\d{4}\b/gu;
const MIN_PHONE_DIGITS = 7;
const TRAILING_PUNCTUATION = /[.,;:!?)\]}]+$/u;

export const looksLikeInstructions = (text: string): boolean =>
  INSTRUCTION_PATTERNS.some((pattern) => pattern.test(text));

const invisibleIn = (text: string): Set<string> => new Set(text.match(INVISIBLE_CHARACTERS) ?? []);

const digitsOf = (phone: string): string => phone.replace(/\D/gu, "");

const phonesIn = (text: string): string[] =>
  (text.match(PHONE) ?? []).map(digitsOf).filter((digits) => digits.length >= MIN_PHONE_DIGITS);

/** Links and email addresses in `inserted` that `known` lacks (ignoring case), and phone numbers it lacks. */
function hasNewContact(inserted: string, known: string): boolean {
  const lowerKnown = known.toLowerCase();
  const links = [...(inserted.match(LINK) ?? []), ...(inserted.match(EMAIL) ?? [])].map((link) =>
    link.replace(TRAILING_PUNCTUATION, "").toLowerCase(),
  );
  if (links.some((link) => !lowerKnown.includes(link))) return true;
  const knownPhones = phonesIn(known);
  // The same number with or without its country code.
  return phonesIn(inserted).some(
    (phone) => !knownPhones.some((other) => other.endsWith(phone) || phone.endsWith(other)),
  );
}

/**
 * Checks what a suggestion writes into the document: its inserted text and its note. Refused: an invisible character
 * its paragraph doesn't already have, text that reads as instructions to an AI, or an edit inserting more than
 * 3 × its paragraph + 400 characters (a new paragraph and a note may be long). A link, email address or phone number
 * found in neither the context nor the paragraph makes it high risk, tagged `contact`.
 */
export function guardSuggestion(input: GuardInput): GuardResult {
  const { kind, base, inserted, context, note = "" } = input;
  const written = [inserted, note];
  const present = invisibleIn(base);
  if (written.some((text) => [...invisibleIn(text)].some((char) => !present.has(char)))) {
    return { ok: false, rejected: "invisible_characters" };
  }
  if (written.some(looksLikeInstructions)) return { ok: false, rejected: "instruction_echo" };
  if (kind === "edit" && inserted.length > SIZE_FACTOR * base.length + SIZE_ALLOWANCE) {
    return { ok: false, rejected: "too_large" };
  }
  const known = `${context}\n${base}`;
  if (written.some((text) => hasNewContact(text, known))) return { ok: true, risk: "high", tags: ["contact"] };
  return { ok: true };
}
