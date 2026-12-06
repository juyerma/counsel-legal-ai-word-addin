export type Token = { text: string; start: number; end: number; word: boolean };

const TOKEN = /[\p{L}\p{N}]+(?:['’][\p{L}\p{N}]+)*|\s+|[^\s\p{L}\p{N}]/gu;
const WORD_START = /^[\p{L}\p{N}]/u;

/**
 * Splits `text` into words (letters/digits, with inner apostrophes), whitespace runs and single
 * punctuation characters. Tokens cover `text` contiguously; offsets are UTF-16.
 */
export function tokenize(text: string): Token[] {
  return Array.from(text.matchAll(TOKEN), (match) => ({
    text: match[0],
    start: match.index,
    end: match.index + match[0].length,
    word: WORD_START.test(match[0]),
  }));
}
