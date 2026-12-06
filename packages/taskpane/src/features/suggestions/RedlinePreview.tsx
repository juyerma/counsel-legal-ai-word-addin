import { makeStyles, mergeClasses } from "@fluentui/react-components";
import type { TextOp } from "@counsel/shared";

const useStyles = makeStyles({
  root: {
    display: "block",
    color: "var(--c-ink)",
    fontSize: "13px",
    lineHeight: "20px",
    textAlign: "left",
    whiteSpace: "pre-wrap",
    overflowWrap: "anywhere",
  },
  cut: { color: "var(--c-muted)" },
  // Never colour alone: struck through and underlined as well.
  del: { color: "var(--c-del)", textDecorationLine: "line-through" },
  ins: { color: "var(--c-ins)", textDecorationLine: "underline", textUnderlineOffset: "2px" },
  // A hair of space between a deletion and its replacement, so they don't read as one word.
  afterDel: { marginLeft: "2px" },
});

/** About this much unchanged text shows before the first change and after the last. */
export const CONTEXT_CHARS = 60;
/** A cut moves to a word break this close by, so it doesn't split a word. */
const SNAP_CHARS = 16;

type Segment =
  | { kind: "text"; text: string }
  /** Text left out: `…` at either end, ` … ` between changes. */
  | { kind: "cut"; text: string }
  | { kind: "change"; deleted: string; inserted: string; label: string };

const isSpace = (ch: string | undefined) => ch !== undefined && /\s/.test(ch);

/** Where text after a cut at `at` starts: just after a space a little further on (before `limit`), else `at`. */
function startAfterSpace(text: string, at: number, limit: number): number {
  for (let i = at; i < Math.min(at + SNAP_CHARS, limit); i++) if (isSpace(text[i])) return i + 1;
  return at;
}

/** Where text before a cut at `at` ends: at a space a little earlier (after `limit`), else `at`. */
function endAtSpace(text: string, at: number, limit: number): number {
  for (let i = at; i > Math.max(at - SNAP_CHARS, limit); i--) if (isSpace(text[i])) return i;
  return at;
}

const spoken = (text: string) => text.replace(/\s+/g, " ").trim();

/** "deleted: X; inserted: Y", leaving out a side that is empty or only whitespace. */
function changeLabel(deleted: string, inserted: string): string {
  const parts: string[] = [];
  if (spoken(deleted) !== "") parts.push(`deleted: ${spoken(deleted)}`);
  if (spoken(inserted) !== "") parts.push(`inserted: ${spoken(inserted)}`);
  return parts.join("; ");
}

/**
 * `baseText` with `ops` (sorted, disjoint) as changes: about `CONTEXT_CHARS` of unchanged text before the first and
 * after the last, and only the ends of a long unchanged stretch between two, with cuts where text is left out.
 */
export function redlineSegments(baseText: string, ops: readonly TextOp[]): Segment[] {
  const first = ops[0];
  const last = ops.at(-1);
  if (first === undefined || last === undefined) {
    if (baseText.length <= 2 * CONTEXT_CHARS) return [{ kind: "text", text: baseText }];
    return [
      { kind: "text", text: baseText.slice(0, endAtSpace(baseText, 2 * CONTEXT_CHARS, 0)) },
      { kind: "cut", text: "…" },
    ];
  }
  const segments: Segment[] = [];
  const text = (from: number, to: number) => {
    if (to > from) segments.push({ kind: "text", text: baseText.slice(from, to) });
  };

  let cursor = Math.max(0, first.start - CONTEXT_CHARS);
  if (cursor > 0) {
    cursor = startAfterSpace(baseText, cursor, first.start);
    segments.push({ kind: "cut", text: "…" });
  }
  for (const op of ops) {
    if (op.start - cursor > 2 * CONTEXT_CHARS + SNAP_CHARS) {
      text(cursor, endAtSpace(baseText, cursor + CONTEXT_CHARS, cursor));
      segments.push({ kind: "cut", text: " … " });
      cursor = startAfterSpace(baseText, op.start - CONTEXT_CHARS, op.start);
    }
    text(cursor, op.start);
    const deleted = baseText.slice(op.start, op.end);
    segments.push({ kind: "change", deleted, inserted: op.insert, label: changeLabel(deleted, op.insert) });
    cursor = op.end;
  }
  const end = Math.min(baseText.length, last.end + CONTEXT_CHARS);
  if (end < baseText.length) {
    text(cursor, endAtSpace(baseText, end, last.end));
    segments.push({ kind: "cut", text: "…" });
  } else {
    text(cursor, baseText.length);
  }
  return segments;
}

export type RedlinePreviewProps = { baseText: string; ops: readonly TextOp[] };

/**
 * The paragraph around a suggestion's changes, deletions struck through and insertions underlined; each change reads
 * "deleted: X; inserted: Y" to assistive technology. The text is model output: only ever text nodes.
 */
export function RedlinePreview({ baseText, ops }: RedlinePreviewProps) {
  const styles = useStyles();
  return (
    <span className={styles.root} data-testid="redline">
      {redlineSegments(baseText, ops).map((segment, index) => {
        switch (segment.kind) {
          case "text":
            return segment.text;
          case "cut":
            return (
              <span key={index} className={styles.cut}>
                {segment.text}
              </span>
            );
          case "change": {
            const marks = (
              <>
                {segment.deleted !== "" && <del className={styles.del}>{segment.deleted}</del>}
                {segment.inserted !== "" && (
                  <ins className={mergeClasses(styles.ins, segment.deleted !== "" && styles.afterDel)}>
                    {segment.inserted}
                  </ins>
                )}
              </>
            );
            // A whitespace-only change has nothing to say; it stays as marked text.
            return segment.label === "" ? (
              <span key={index}>{marks}</span>
            ) : (
              <span key={index} role="img" aria-label={segment.label}>
                {marks}
              </span>
            );
          }
        }
      })}
    </span>
  );
}
