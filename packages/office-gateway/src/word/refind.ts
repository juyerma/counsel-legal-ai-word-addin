/** A paragraph as re-finding sees it: `key` names it, `text` is its canonical text, `ordinal` its position. */
export type RefindParagraph = { key: string; text: string; ordinal: number };

export type Refound = { kind: "found"; key: string } | { kind: "none" } | { kind: "ambiguous" };

/**
 * A paragraph to locate by its `pid`, or, once that id is gone, by its exact canonical `text` (the one nearest
 * `ordinal` when several paragraphs read it).
 */
export type ParagraphWant = { pid: string; text?: string; ordinal?: number };

/**
 * Finds a paragraph whose id is gone by its exact text. One match is found; of several, the one strictly nearest
 * to `want.ordinal`, else they are ambiguous (and always without an ordinal). Empty text is never found.
 */
export function refindByText(paragraphs: RefindParagraph[], want: { text: string; ordinal?: number }): Refound {
  if (want.text === "") return { kind: "none" };
  const matches = paragraphs.filter((p) => p.text === want.text);
  const [only] = matches;
  if (only === undefined) return { kind: "none" };
  if (matches.length === 1) return { kind: "found", key: only.key };
  const { ordinal } = want;
  if (ordinal === undefined) return { kind: "ambiguous" };
  const [nearest, next] = matches
    .map((p) => ({ key: p.key, distance: Math.abs(p.ordinal - ordinal) }))
    .sort((x, y) => x.distance - y.distance);
  return nearest !== undefined && next !== undefined && nearest.distance < next.distance
    ? { kind: "found", key: nearest.key }
    : { kind: "ambiguous" };
}

/**
 * Re-finds, by pid, several paragraphs whose ids are gone (`refindByText`). A paragraph is one want's at most: one
 * that `taken` names (another want's, found by its id) is never re-found, and one that several wants re-find is
 * ambiguous for each of them. Wants found nowhere are absent.
 */
export function refindMissing(
  paragraphs: RefindParagraph[],
  wants: (ParagraphWant & { text: string })[],
  taken: ReadonlySet<string>,
): Map<string, Exclude<Refound, { kind: "none" }>> {
  const free = paragraphs.filter((p) => !taken.has(p.key));
  const refound = wants.map((want) => [want.pid, refindByText(free, want)] as const);
  const claims = new Map<string, number>();
  for (const [, r] of refound) if (r.kind === "found") claims.set(r.key, (claims.get(r.key) ?? 0) + 1);
  const out = new Map<string, Exclude<Refound, { kind: "none" }>>();
  for (const [pid, r] of refound) {
    if (r.kind === "none") continue;
    out.set(pid, r.kind === "found" && (claims.get(r.key) ?? 0) > 1 ? { kind: "ambiguous" } : r);
  }
  return out;
}
