import {
  Button,
  Dialog,
  DialogActions,
  DialogBody,
  DialogContent,
  DialogSurface,
  DialogTitle,
  makeStyles,
  tokens,
} from "@fluentui/react-components";
import type { KeyboardEvent } from "react";
import { t } from "../../strings/t";
import { RADIUS_CARD } from "../../theme/tokens";

// The dialog renders in a portal, outside the pane root and its --c-* variables: Fluent tokens only.
const useStyles = makeStyles({
  surface: {
    maxWidth: "min(360px, calc(100vw - 24px))",
    padding: "20px",
    borderRadius: RADIUS_CARD,
    boxShadow: tokens.shadow16,
  },
  title: { fontSize: "15px", lineHeight: "22px", fontWeight: tokens.fontWeightSemibold },
  body: { fontSize: "13px", lineHeight: "20px", color: tokens.colorNeutralForeground2 },
});

export type RejectDialogProps = {
  open: boolean;
  /** How many of the run's changes the reject will undo. */
  count: number;
  onConfirm: () => void;
  onDismiss: () => void;
};

/**
 * Asks before Reject this run. Esc closes it and goes no further, so it never also stops a run that is streaming
 * (Esc anywhere else in the pane does).
 */
export function RejectDialog({ open, count, onConfirm, onDismiss }: RejectDialogProps) {
  const styles = useStyles();
  const keepEscape = (event: KeyboardEvent) => {
    if (event.key === "Escape") event.stopPropagation();
  };
  return (
    <Dialog
      open={open}
      onOpenChange={(_, data) => {
        if (!data.open) onDismiss();
      }}
    >
      <DialogSurface className={styles.surface} onKeyDown={keepEscape}>
        <DialogBody>
          <DialogTitle className={styles.title}>{t("reject.title")}</DialogTitle>
          <DialogContent className={styles.body}>{t("reject.body", { n: count })}</DialogContent>
          <DialogActions>
            <Button appearance="secondary" onClick={onDismiss}>
              {t("reject.cancel")}
            </Button>
            <Button appearance="primary" onClick={onConfirm}>
              {t("reject.confirm")}
            </Button>
          </DialogActions>
        </DialogBody>
      </DialogSurface>
    </Dialog>
  );
}
