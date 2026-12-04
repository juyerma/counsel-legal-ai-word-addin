/** Word's limit on the length of search text. */
export const WORD_SEARCH_MAX = 255;

/** Makes `q` literal for a non-wildcard Word search: `^` starts a special code there, so it's doubled. */
export function escapeWordSearch(q: string): string {
  return q.replaceAll("^", "^^");
}

/** Escaped search text for the longest prefix of `text` that fits Word's limit, never splitting a `^^` or a code point. */
export function escapeWordSearchPrefix(text: string): string {
  let out = "";
  for (const ch of text) {
    const escaped = escapeWordSearch(ch);
    if (out.length + escaped.length > WORD_SEARCH_MAX) break;
    out += escaped;
  }
  return out;
}
