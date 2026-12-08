import type { SnapshotParagraph, WordSnapshot } from "@counsel/shared";

/** The run's document as the pane captured it: the text citations and edits are checked against. */
export interface SnapshotIndex {
  readonly paragraphs: readonly SnapshotParagraph[];
  get(pid: string): { text: string; ordinal: number } | undefined;
  /** The whole paragraph `pid` names; the first one when the snapshot repeats it, as for `get`. */
  paragraph(pid: string): SnapshotParagraph | undefined;
}

export function createSnapshotIndex(snapshot: WordSnapshot): SnapshotIndex {
  const byPid = new Map<string, SnapshotParagraph>();
  for (const paragraph of snapshot.paragraphs) {
    if (!byPid.has(paragraph.pid)) byPid.set(paragraph.pid, paragraph);
  }
  return {
    paragraphs: snapshot.paragraphs,
    get: (pid) => {
      const paragraph = byPid.get(pid);
      return paragraph === undefined ? undefined : { text: paragraph.text, ordinal: paragraph.ordinal };
    },
    paragraph: (pid) => byPid.get(pid),
  };
}
