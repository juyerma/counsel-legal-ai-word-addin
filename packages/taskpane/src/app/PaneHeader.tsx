import { Button, makeStyles, tokens, Tooltip } from "@fluentui/react-components";
import { AddRegular, HistoryRegular, SettingsRegular } from "@fluentui/react-icons";
import type { ReactNode, RefObject } from "react";
import { t } from "../strings/t";

// History and the mark, then New thread and Settings, hold the ends of the first row; the matter slot flows into the
// middle and the rows below.
const useStyles = makeStyles({
  root: {
    display: "grid",
    gridTemplateColumns: "32px 32px minmax(0, 1fr) 32px 32px",
    alignItems: "center",
    columnGap: tokens.spacingHorizontalS,
    rowGap: "8px",
  },
  history: { gridRow: 1, gridColumn: 1, minWidth: "32px", width: "32px", height: "32px" },
  mark: {
    gridRow: 1,
    gridColumn: 2,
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
  newThread: { gridRow: 1, gridColumn: 4, minWidth: "32px", width: "32px", height: "32px" },
  settings: { gridRow: 1, gridColumn: 5, minWidth: "32px", width: "32px", height: "32px" },
});

export type PaneHeaderProps = {
  /** The matter picker. */
  matter: ReactNode;
  /** History shows in place of the thread. */
  historyOpen: boolean;
  /** Opens History (on the Threads tab), or closes it while it shows. */
  onHistory: () => void;
  /** The History button, for focus to return to when History closes. */
  historyButton?: RefObject<HTMLButtonElement>;
  /** New thread is offered on the Threads tab only. */
  showNewThread: boolean;
  /** False while a run is active or Counsel is writing to the document. */
  canStartNew: boolean;
  onNewThread: () => void;
  /** Settings shows in place of the thread. */
  settingsOpen: boolean;
  /** Opens Settings (on the Threads tab), or closes it while it shows. */
  onSettings: () => void;
  /** The Settings button, for focus to return to when Settings closes. */
  settingsButton?: RefObject<HTMLButtonElement>;
};

/** History, the "C" mark (the pane's heading, named Counsel), the matter, New thread, and Settings. */
export function PaneHeader({
  matter,
  historyOpen,
  onHistory,
  historyButton,
  showNewThread,
  canStartNew,
  onNewThread,
  settingsOpen,
  onSettings,
  settingsButton,
}: PaneHeaderProps) {
  const styles = useStyles();
  return (
    <header className={styles.root}>
      <Tooltip content={t("history.title")} relationship="label">
        <Button
          ref={historyButton}
          className={styles.history}
          appearance="subtle"
          icon={<HistoryRegular />}
          aria-expanded={historyOpen}
          onClick={onHistory}
        />
      </Tooltip>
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
      <Tooltip content={t("settings.title")} relationship="label">
        <Button
          ref={settingsButton}
          className={styles.settings}
          appearance="subtle"
          icon={<SettingsRegular />}
          aria-expanded={settingsOpen}
          onClick={onSettings}
        />
      </Tooltip>
    </header>
  );
}
