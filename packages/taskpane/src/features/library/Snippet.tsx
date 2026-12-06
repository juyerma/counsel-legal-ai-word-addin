import { makeStyles } from "@fluentui/react-components";
import type { LibrarySnippet } from "@counsel/shared";
import { Fragment, type ReactNode } from "react";

const useStyles = makeStyles({
  // Bold, and in ink beside the muted text around it.
  mark: { color: "var(--c-ink)", fontWeight: 600 },
});

export type SnippetProps = {
  snippet: LibrarySnippet;
  id?: string;
  className?: string;
};

/**
 * A search result's snippet as text, each matched word in `<strong>`. The elements are built from the marks' offsets
 * (sorted, never overlapping); the text is never read as markup.
 */
export function Snippet({ snippet: { text, marks }, id, className }: SnippetProps) {
  const styles = useStyles();
  const parts: ReactNode[] = [];
  let at = 0;
  for (const [start, end] of marks) {
    if (start > at) parts.push(<Fragment key={`text-${at}`}>{text.slice(at, start)}</Fragment>);
    parts.push(
      <strong key={`mark-${start}`} className={styles.mark}>
        {text.slice(start, end)}
      </strong>,
    );
    at = end;
  }
  if (at < text.length) parts.push(<Fragment key={`text-${at}`}>{text.slice(at)}</Fragment>);
  return (
    <span id={id} className={className}>
      {parts}
    </span>
  );
}
