/**
 * A paragraph as re-finding sees it: `key` names it, `text` is its canonical text, `ordinal` its position.
 * `deletedText` is the text it reads with the text marked as deleted, read only where a want needs it (a paragraph
 * whose canonical text is `""` may be one Counsel deleted as a tracked change).
 */
export type RefindParagraph = { key: string; text: string; ordinal: number; deletedText?: string };

export type Refound = { kind: "found"; key: string } | { kind: "none" } | { kind: "ambiguous" };

/**
 * What a paragraph whose id is gone is found again by: its exact canonical `text`; or, for a paragraph Counsel
 * deleted as a tracked change (which reads `""`), `deletedText`, the text it reads marked as deleted. Of several
 * matches, the one nearest `ordinal` counts.
 */
export type RefindBy = { text?: string; deletedText?: string; ordinal?: number };

/** A paragraph to locate by its `pid`, or, once that id is gone, by its text (`RefindBy`). */
export type ParagraphWant = RefindBy & { pid: string };

/** Whether `want` can find anything: empty text is never found. */
export function canRefind(want: RefindBy): boolean {
  return want.deletedText !== undefined ? want.deletedText !== "" : want.text !== undefined && want.text !== "";
}

/**
 * Finds a paragraph whose id is gone by its exact text (`RefindBy`; `deletedText`, when given, is matched among the
 * paragraphs reading `""`). One match is found; of several, the one strictly nearest to `want.ordinal`, else they are
 * ambiguous (and always without an ordinal). Empty text is never found.
 */
export function refindByText(paragraphs: RefindParagraph[], want: RefindBy): Refound {
  if (!canRefind(want)) return { kind: "none" };
  const { deletedText } = want;
  const matches =
    deletedText !== undefined
      ? paragraphs.filter((p) => p.text === "" && p.deletedText === deletedText)
      : paragraphs.filter((p) => p.text === want.text);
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
 * that `taken` names (found by its id for another want) or that several wants re-find is ambiguous for each of
 * them. Wants found nowhere are absent.
 */
export function refindMissing(
  paragraphs: RefindParagraph[],
  wants: ParagraphWant[],
  taken: ReadonlySet<string>,
): Map<string, Exclude<Refound, { kind: "none" }>> {
  const refound = wants.map((want) => [want.pid, refindByText(paragraphs, want)] as const);
  const claims = new Map<string, number>();
  for (const [, r] of refound) if (r.kind === "found") claims.set(r.key, (claims.get(r.key) ?? 0) + 1);
  const out = new Map<string, Exclude<Refound, { kind: "none" }>>();
  for (const [pid, r] of refound) {
    if (r.kind === "none") continue;
    const shared = r.kind === "found" && (taken.has(r.key) || (claims.get(r.key) ?? 0) > 1);
    out.set(pid, shared ? { kind: "ambiguous" } : r);
  }
  return out;
}
