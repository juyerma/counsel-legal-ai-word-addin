import { Button, makeStyles, tokens, Tooltip } from "@fluentui/react-components";
import { AddRegular } from "@fluentui/react-icons";
import { t } from "../strings/t";

const useStyles = makeStyles({
  root: {
    display: "grid",
    gridTemplateColumns: "32px minmax(0, 1fr) 32px",
    alignItems: "center",
    gap: tokens.spacingHorizontalS,
  },
  mark: {
    width: "32px",
    height: "32px",
    fontFamily: "var(--c-serif)",
    fontSize: "22px",
    lineHeight: "32px",
    textAlign: "center",
    color: "var(--c-ink)",
    userSelect: "none",
  },
  title: {
    margin: 0,
    overflow: "hidden",
    textAlign: "center",
    textOverflow: "ellipsis",
    whiteSpace: "nowrap",
    fontSize: "13px",
    fontWeight: tokens.fontWeightSemibold,
    lineHeight: "20px",
    color: "var(--c-ink)",
  },
  newThread: { minWidth: "32px", width: "32px", height: "32px" },
});

export type PaneHeaderProps = {
  /**
   * The open thread's title, cut with an ellipsis to fit and shown in full on hover; the app name when there is none.
   */
  title?: string;
  /** False while a run is active or Counsel is writing to the document. */
  canStartNew: boolean;
  onNewThread: () => void;
};

export function PaneHeader({ title = t("app.title"), canStartNew, onNewThread }: PaneHeaderProps) {
  const styles = useStyles();
  return (
    <header className={styles.root}>
      <span className={styles.mark} aria-hidden="true">
        C
      </span>
      <h1 className={styles.title} title={title}>
        {title}
      </h1>
      <Tooltip content={t("thread.new")} relationship="label">
        <Button
          className={styles.newThread}
          appearance="subtle"
          icon={<AddRegular />}
          disabled={!canStartNew}
          onClick={onNewThread}
        />
      </Tooltip>
    </header>
  );
}
