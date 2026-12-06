import { makeStyles, mergeClasses } from "@fluentui/react-components";
import { Dismiss12Regular } from "@fluentui/react-icons";
import { t } from "../../strings/t";

const useStyles = makeStyles({
  chip: {
    display: "inline-flex",
    alignItems: "center",
    maxWidth: "100%",
    minHeight: "22px",
    padding: "0 9px",
    borderRadius: "999px",
    backgroundColor: "var(--c-chip)",
    color: "var(--c-chip-ink)",
    fontSize: "12px",
    fontWeight: 600,
    lineHeight: "16px",
  },
  removable: { minHeight: "32px", paddingRight: 0 },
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

export type AgentChipProps = {
  name: string;
  /** Shows a remove button. */
  onRemove?: () => void;
};

/** An agent's name in the agent chip colours; removable in the composer. */
export function AgentChip({ name, onRemove }: AgentChipProps) {
  const styles = useStyles();
  return (
    <span className={mergeClasses(styles.chip, onRemove !== undefined && styles.removable)}>
      <span className={styles.name}>{name}</span>
      {onRemove !== undefined && (
        <button
          type="button"
          className={styles.remove}
          aria-label={t("composer.removeAgent", { name })}
          onClick={onRemove}
        >
          <Dismiss12Regular />
        </button>
      )}
    </span>
  );
}
