/** Characters of context kept on each side of a search hit. */
export const SNIPPET_CONTEXT = 80;
export const SNIPPET_MAX = 200;

/** Up to 80 characters either side of the hit at `index`, at most 200 characters in all. */
export function searchSnippet(text: string, index: number, length: number): string {
  const start = Math.max(0, index - SNIPPET_CONTEXT);
  const end = Math.min(text.length, index + length + SNIPPET_CONTEXT, start + SNIPPET_MAX);
  return text.slice(start, end);
}

const escapeRegExp = (s: string) => s.replace(/[.*+?^${}()|[\]\\]/g, "\\$&");

/** Non-overlapping occurrences of `query` in `text`, left to right; case-insensitive unless `matchCase`. */
export function findMatches(text: string, query: string, matchCase: boolean): { index: number; length: number }[] {
  if (query.length === 0) return [];
  const re = new RegExp(escapeRegExp(query), matchCase ? "gu" : "giu");
  return Array.from(text.matchAll(re), (m) => ({ index: m.index, length: m[0].length }));
}
