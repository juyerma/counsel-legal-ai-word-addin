import {
  tokenize,
  type LibraryDocSummary,
  type LibrarySearchResult,
  type LibrarySnippet,
  type Token,
} from "@counsel/shared";
import type { LibraryDocument, LibraryQuery } from "./library";

const DEFAULT_LIMIT = 20;
const MAX_LIMIT = 50;
const TITLE_WEIGHT = 5;
const SNIPPET_LENGTH = 160;
/** How much text a snippet shows before its first match. */
const LEAD_IN = 40;
const ELLIPSIS = "…";

const wordsOf = (text: string): Token[] => tokenize(text).filter((token) => token.word);
/** The token's text to compare: lower case, with a curly apostrophe (U+2019) as a straight one; same length. */
const lower = (token: Token): string => token.text.toLowerCase().replace(/\u2019/gu, "'");

/**
 * At most SNIPPET_LENGTH characters of `text`, starting a little before `first` (or at the start without it) and
 * cut only between words, with an ellipsis where text is left out. Each of the `matched` words inside it is marked.
 */
function snippetOf(text: string, words: Token[], matched: Token[], first: Token | undefined): LibrarySnippet {
  let start = 0;
  let end = text.length;
  if (text.length > SNIPPET_LENGTH) {
    if (first !== undefined) {
      const from = Math.max(0, Math.min(first.start - LEAD_IN, text.length - SNIPPET_LENGTH));
      start = from === 0 ? 0 : (words.find((word) => word.start >= from)?.start ?? first.start);
    }
    end = Math.min(text.length, start + SNIPPET_LENGTH);
    const cut = words.find((word) => word.start < end && end < word.end);
    if (cut !== undefined) end = Math.max(start, cut.start);
    while (end > start && end < text.length && /\s/u.test(text.charAt(end - 1))) end -= 1;
  }
  const before = start > 0 ? ELLIPSIS : "";
  const after = end < text.length ? ELLIPSIS : "";
  const shift = before.length - start;
  return {
    text: `${before}${text.slice(start, end)}${after}`,
    marks: matched
      .filter((word) => word.start >= start && word.end <= end)
      .map((word): [number, number] => [word.start + shift, word.end + shift]),
  };
}

const summaryOf = (doc: LibraryDocument): LibraryDocSummary => ({
  id: doc.id,
  title: doc.title,
  fileName: doc.fileName,
  ...(doc.matter === undefined ? {} : { matter: doc.matter }),
  type: doc.type,
  ...(doc.date === undefined ? {} : { date: doc.date }),
});

/**
 * Filters `docs` by matter and type and ranks them for `q`, ignoring punctuation, case and whether an apostrophe is
 * curly or straight. A document matches when every query word is a whole word of its title or text, except the last
 * query word, which may start one. Its score is how often the query words occur in its text, plus TITLE_WEIGHT for
 * each query word in its title. `docs` come in list order, which an empty query keeps.
 */
export function searchDocuments(docs: LibraryDocument[], query: LibraryQuery): LibrarySearchResult[] {
  const limit = Math.max(0, Math.min(query.limit ?? DEFAULT_LIMIT, MAX_LIMIT));
  const queryWords = wordsOf(query.q).map(lower);
  const tests = queryWords.map((wanted, index) =>
    index === queryWords.length - 1
      ? (word: string) => word.startsWith(wanted)
      : (word: string) => word === wanted,
  );
  const candidates = docs.filter(
    (doc) =>
      (query.matter === undefined || doc.matter === query.matter) &&
      (query.type === undefined || doc.type === query.type),
  );

  if (tests.length === 0) {
    return candidates
      .slice(0, limit)
      .map((doc) => ({ ...summaryOf(doc), snippet: snippetOf(doc.text, wordsOf(doc.text), [], undefined) }));
  }

  const ranked: { result: LibrarySearchResult; score: number }[] = [];
  for (const doc of candidates) {
    const titleWords = wordsOf(doc.title).map(lower);
    const words = wordsOf(doc.text);
    const textWords = words.map(lower);
    let score = 0;
    const everyWord = tests.every((test) => {
      const inTitle = titleWords.some(test);
      const inText = textWords.filter(test).length;
      score += inText + (inTitle ? TITLE_WEIGHT : 0);
      return inTitle || inText > 0;
    });
    if (!everyWord) continue;
    const matched = words.filter((word) => tests.some((test) => test(lower(word))));
    ranked.push({ result: { ...summaryOf(doc), snippet: snippetOf(doc.text, words, matched, matched[0]) }, score });
  }
  return ranked
    .sort((a, b) => b.score - a.score || a.result.title.localeCompare(b.result.title))
    .slice(0, limit)
    .map(({ result }) => result);
}
