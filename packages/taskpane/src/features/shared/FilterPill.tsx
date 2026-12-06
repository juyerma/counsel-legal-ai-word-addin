import { makeStyles, mergeClasses, ToggleButton } from "@fluentui/react-components";
import { Checkmark16Regular } from "@fluentui/react-icons";
import type { ReactNode } from "react";
import { DisabledReason } from "./DisabledReason";

const useStyles = makeStyles({
  pill: {
    minWidth: 0,
    minHeight: "32px",
    padding: "0 12px",
    border: "1px solid var(--c-line)",
    borderRadius: "999px",
    backgroundColor: "var(--c-surface)",
    color: "var(--c-ink)",
    fontSize: "13px",
    fontWeight: 400,
    ":hover": { backgroundColor: "var(--c-soft)", border: "1px solid var(--c-line)", color: "var(--c-ink)" },
    ":hover:active": { backgroundColor: "var(--c-line)", border: "1px solid var(--c-line)", color: "var(--c-ink)" },
  },
  // Not by colour alone: the chosen pill also has a check and is pressed.
  chosen: {
    border: "1px solid var(--c-primary)",
    backgroundColor: "var(--c-primary)",
    color: "var(--c-on-primary)",
    fontWeight: 600,
    ":hover": {
      border: "1px solid var(--c-primary)",
      backgroundColor: "var(--c-primary)",
      color: "var(--c-on-primary)",
    },
    ":hover:active": {
      border: "1px solid var(--c-primary)",
      backgroundColor: "var(--c-primary)",
      color: "var(--c-on-primary)",
    },
  },
  // Not by colour alone: a pill that can't be chosen is also dashed, and says why.
  disabled: {
    border: "1px dashed var(--c-line)",
    backgroundColor: "transparent",
    color: "var(--c-muted)",
    cursor: "not-allowed",
    ":hover": { border: "1px dashed var(--c-line)", backgroundColor: "transparent", color: "var(--c-muted)" },
    ":hover:active": { border: "1px dashed var(--c-line)", backgroundColor: "transparent", color: "var(--c-muted)" },
  },
});

export type FilterPillProps = {
  /** The filter chosen: the pill is pressed, filled and checked. */
  chosen: boolean;
  /** Why the filter can't be chosen now; the pill is enabled without one. */
  disabledReason?: string;
  onClick: () => void;
  children: ReactNode;
};

/** One of a tab's single-select filters, in a row of pills. */
export function FilterPill({ chosen, disabledReason, onClick, children }: FilterPillProps) {
  const styles = useStyles();
  const disabled = disabledReason !== undefined;
  return (
    <DisabledReason disabled={disabled} reason={disabledReason ?? ""}>
      <ToggleButton
        className={mergeClasses(styles.pill, chosen && styles.chosen, disabled && styles.disabled)}
        shape="circular"
        checked={chosen}
        icon={chosen ? <Checkmark16Regular /> : undefined}
        disabledFocusable={disabled}
        onClick={onClick}
      >
        {children}
      </ToggleButton>
    </DisabledReason>
  );
}
