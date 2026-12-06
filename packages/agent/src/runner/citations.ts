import type { SnapshotIndex } from "../runs/snapshotIndex";

/** True when `quote` is a non-empty substring of the snapshot text of `pid`. */
export function validateCitation(snapshot: SnapshotIndex, pid: string, quote: string): boolean {
  const entry = snapshot.get(pid);
  return entry !== undefined && quote.length > 0 && entry.text.includes(quote);
}
