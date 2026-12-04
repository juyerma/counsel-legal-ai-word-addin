import type { ServedTexts } from "./types";

/** True when `quote` is a non-empty substring of the text served to the model for `pid`. */
export function validateCitation(served: ServedTexts, pid: string, quote: string): boolean {
  const entry = served.get(pid);
  return entry !== undefined && quote.length > 0 && entry.text.includes(quote);
}
