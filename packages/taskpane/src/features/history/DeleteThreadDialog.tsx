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

export type DeleteThreadDialogProps = {
  open: boolean;
  /** The delete is in flight: the dialog stays, and its buttons wait. */
  deleting: boolean;
  onConfirm: () => void;
  onDismiss: () => void;
};

/**
 * Asks before a saved thread is deleted, and says that what its runs applied stays in the document. Esc closes it and
 * goes no further, so it never also closes History.
 */
export function DeleteThreadDialog({ open, deleting, onConfirm, onDismiss }: DeleteThreadDialogProps) {
  const styles = useStyles();
  const keepEscape = (event: KeyboardEvent) => {
    if (event.key === "Escape") event.stopPropagation();
  };
  return (
    <Dialog
      open={open}
      onOpenChange={(_, data) => {
        if (!data.open && !deleting) onDismiss();
      }}
    >
      <DialogSurface className={styles.surface} onKeyDown={keepEscape}>
        <DialogBody>
          <DialogTitle className={styles.title}>{t("deleteThread.title")}</DialogTitle>
          <DialogContent className={styles.body}>{t("deleteThread.body")}</DialogContent>
          <DialogActions>
            <Button appearance="secondary" disabledFocusable={deleting} onClick={onDismiss}>
              {t("deleteThread.cancel")}
            </Button>
            <Button appearance="primary" disabledFocusable={deleting} onClick={onConfirm}>
              {t("deleteThread.confirm")}
            </Button>
          </DialogActions>
        </DialogBody>
      </DialogSurface>
    </Dialog>
  );
}
