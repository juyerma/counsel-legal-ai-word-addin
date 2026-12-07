import { makeStyles } from "@fluentui/react-components";
import type { Suggestion } from "@counsel/shared";
import { t } from "../../strings/t";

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
  anchor: { display: "block", marginBottom: "2px", color: "var(--c-muted)", fontSize: "12px", lineHeight: "18px" },
  cut: { color: "var(--c-muted)" },
  // Never colour alone: struck through and underlined as well.
  del: { color: "var(--c-del)", textDecorationLine: "line-through" },
  ins: { color: "var(--c-ins)", textDecorationLine: "underline", textUnderlineOffset: "2px" },
});

/** At most this much of the paragraph shows; `…` follows when there is more. */
export const PARAGRAPH_PREVIEW_CHARS = 240;

const spoken = (text: string) => text.replace(/\s+/g, " ").trim();

export type ParagraphPreviewProps = { suggestion: Suggestion };

/**
 * A paragraph suggestion: for an insert, a line saying where the new paragraph goes ("After “quote”") and the new
 * paragraph underlined; for a delete, the paragraph struck through. Each reads "inserted paragraph: X" or "deleted
 * paragraph: X" to assistive technology. The text is model output: only ever text nodes.
 */
export function ParagraphPreview({ suggestion }: ParagraphPreviewProps) {
  const styles = useStyles();
  const insert = suggestion.kind === "insertParagraph";
  const text = insert ? (suggestion.paragraph?.text ?? "") : suggestion.baseText;
  const cut = text.length > PARAGRAPH_PREVIEW_CHARS;
  const shown = cut ? text.slice(0, PARAGRAPH_PREVIEW_CHARS) : text;
  const label = t(insert ? "suggestion.insertedParagraph" : "suggestion.deletedParagraph", {
    text: cut ? `${spoken(shown)}…` : spoken(shown),
  });
  const where = suggestion.paragraph?.position === "before" ? "suggestion.insertBefore" : "suggestion.insertAfter";
  return (
    <span className={styles.root} data-testid="paragraph-preview">
      {insert && <span className={styles.anchor}>{t(where, { quote: suggestion.quote })}</span>}
      <span role="img" aria-label={label}>
        {insert ? <ins className={styles.ins}>{shown}</ins> : <del className={styles.del}>{shown}</del>}
        {cut && <span className={styles.cut}>…</span>}
      </span>
    </span>
  );
}
