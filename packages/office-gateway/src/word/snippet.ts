const escapeRegExp = (s: string) => s.replace(/[.*+?^${}()|[\]\\]/g, "\\$&");

/** Non-overlapping occurrences of `query` in `text`, left to right; case-insensitive unless `matchCase`. */
export function findMatches(text: string, query: string, matchCase: boolean): { index: number; length: number }[] {
  if (query.length === 0) return [];
  const re = new RegExp(escapeRegExp(query), matchCase ? "gu" : "giu");
  return Array.from(text.matchAll(re), (m) => ({ index: m.index, length: m[0].length }));
}
