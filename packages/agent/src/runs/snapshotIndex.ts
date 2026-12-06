import type { SnapshotParagraph, WordSnapshot } from "@counsel/shared";

/** The run's document as the pane captured it: the text citations and edits are checked against. */
export interface SnapshotIndex {
  readonly paragraphs: readonly SnapshotParagraph[];
  get(pid: string): { text: string; ordinal: number } | undefined;
}

export function createSnapshotIndex(snapshot: WordSnapshot): SnapshotIndex {
  const byPid = new Map<string, { text: string; ordinal: number }>();
  for (const { pid, text, ordinal } of snapshot.paragraphs) {
    if (!byPid.has(pid)) byPid.set(pid, { text, ordinal });
  }
  return { paragraphs: snapshot.paragraphs, get: (pid) => byPid.get(pid) };
}
