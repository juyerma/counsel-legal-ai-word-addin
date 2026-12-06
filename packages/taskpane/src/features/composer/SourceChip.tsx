import { makeStyles, mergeClasses } from "@fluentui/react-components";
import { Dismiss12Regular, Document16Regular } from "@fluentui/react-icons";
import { t } from "../../strings/t";

const useStyles = makeStyles({
  chip: {
    display: "inline-flex",
    alignItems: "center",
    gap: "4px",
    maxWidth: "100%",
    minHeight: "22px",
    padding: "0 9px 0 7px",
    boxSizing: "border-box",
    borderRadius: "999px",
    backgroundColor: "var(--c-src)",
    color: "var(--c-ink)",
    fontSize: "12px",
    fontWeight: 600,
    lineHeight: "16px",
  },
  removable: { minHeight: "32px", paddingRight: 0 },
  icon: { flexShrink: 0 },
  name: { overflow: "hidden", textOverflow: "ellipsis", whiteSpace: "nowrap" },
  remove: {
    display: "inline-flex",
    alignItems: "center",
    justifyContent: "center",
    flexShrink: 0,
    width: "32px",
    height: "32px",
    padding: 0,
    border: "none",
    borderRadius: "999px",
    backgroundColor: "transparent",
    color: "inherit",
    cursor: "pointer",
    ":hover": { backgroundColor: "var(--c-soft)" },
    ":focus-visible": { outline: "2px solid var(--c-ink)", outlineOffset: "-4px" },
  },
});

export type SourceChipProps = {
  /** The document's title, shown as the chip's tooltip. */
  title: string;
  fileName: string;
  /** Shows a remove button. */
  onRemove?: () => void;
};

/**
 * An attached Library document: a document icon and its file name in the source-chip colours (the icon tells it from
 * an agent chip without colour); removable in the composer.
 */
export function SourceChip({ title, fileName, onRemove }: SourceChipProps) {
  const styles = useStyles();
  return (
    <span className={mergeClasses(styles.chip, onRemove !== undefined && styles.removable)} title={title}>
      <Document16Regular className={styles.icon} aria-hidden="true" />
      <span className={styles.name}>{fileName}</span>
      {onRemove !== undefined && (
        <button
          type="button"
          className={styles.remove}
          aria-label={t("composer.removeSource", { fileName })}
          onClick={onRemove}
        >
          <Dismiss12Regular />
        </button>
      )}
    </span>
  );
}
