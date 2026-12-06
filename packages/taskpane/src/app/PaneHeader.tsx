import { Button, makeStyles, tokens, Tooltip } from "@fluentui/react-components";
import { AddRegular } from "@fluentui/react-icons";
import type { ReactNode } from "react";
import { t } from "../strings/t";

// The mark and New thread hold the ends of the first row; the matter slot flows into the middle and the rows below.
const useStyles = makeStyles({
  root: {
    display: "grid",
    gridTemplateColumns: "32px minmax(0, 1fr) 32px",
    alignItems: "center",
    columnGap: tokens.spacingHorizontalS,
    rowGap: "8px",
  },
  mark: {
    gridRow: 1,
    gridColumn: 1,
    width: "32px",
    height: "32px",
    margin: 0,
    fontFamily: "var(--c-serif)",
    fontSize: "22px",
    fontWeight: tokens.fontWeightRegular,
    lineHeight: "32px",
    textAlign: "center",
    color: "var(--c-ink)",
    userSelect: "none",
  },
  newThread: { gridRow: 1, gridColumn: 3, minWidth: "32px", width: "32px", height: "32px" },
});

export type PaneHeaderProps = {
  /** The matter picker. */
  matter: ReactNode;
  /** New thread is offered on the Threads tab only. */
  showNewThread: boolean;
  /** False while a run is active or Counsel is writing to the document. */
  canStartNew: boolean;
  onNewThread: () => void;
};

/** The "C" mark (the pane's heading, named Counsel), the matter, and New thread. */
export function PaneHeader({ matter, showNewThread, canStartNew, onNewThread }: PaneHeaderProps) {
  const styles = useStyles();
  return (
    <header className={styles.root}>
      <h1 className={styles.mark} aria-label={t("app.title")}>
        C
      </h1>
      {matter}
      {showNewThread && (
        <Tooltip content={t("thread.new")} relationship="label">
          <Button
            className={styles.newThread}
            appearance="subtle"
            icon={<AddRegular />}
            disabled={!canStartNew}
            onClick={onNewThread}
          />
        </Tooltip>
      )}
    </header>
  );
}
