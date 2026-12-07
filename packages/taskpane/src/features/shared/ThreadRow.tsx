import { Button, makeStyles, mergeClasses } from "@fluentui/react-components";
import { useId, useRef, type MouseEvent, type ReactNode } from "react";
import { DisabledReason } from "./DisabledReason";

const useStyles = makeStyles({
  // The title shares its line with the action, if any; the meta line runs under it.
  row: {
    display: "grid",
    gridTemplateColumns: "minmax(0, 1fr)",
    columnGap: "10px",
    rowGap: "2px",
    alignItems: "center",
    padding: "8px",
    borderRadius: "var(--c-radius-btn)",
    cursor: "pointer",
    ":hover": { backgroundColor: "var(--c-soft)" },
    ":focus-within": { backgroundColor: "var(--c-soft)" },
  },
  withAction: { gridTemplateColumns: "minmax(0, 1fr) 32px" },
  name: {
    gridColumn: 1,
    gridRow: 1,
    justifySelf: "start",
    justifyContent: "flex-start",
    minWidth: 0,
    maxWidth: "100%",
    height: "auto",
    padding: 0,
    color: "var(--c-ink)",
    fontSize: "13px",
    fontWeight: 600,
    lineHeight: "20px",
    textAlign: "start",
    overflowWrap: "anywhere",
    ":hover": { color: "var(--c-ink)" },
    ":hover:active": { color: "var(--c-ink)" },
  },
  // Not by colour alone: it says why when hovered or focused.
  nameBusy: {
    color: "var(--c-muted)",
    ":hover": { color: "var(--c-muted)" },
    ":hover:active": { color: "var(--c-muted)" },
  },
  meta: { gridColumn: 1, gridRow: 2, color: "var(--c-muted)", fontSize: "12px", lineHeight: "16px" },
  action: { gridColumn: 2, gridRow: "1 / 3" },
});

export type ThreadRowProps = {
  /** The saved thread's id; its title carries it as `data-thread-open`. */
  id: string;
  title: string;
  /** The line under the title, which describes it: when it ran, say. */
  meta: string;
  /** Opening it has to wait: the title is disabled, described by `busyReason`. */
  openBusy: boolean;
  busyReason: string;
  onOpen: () => void;
  /** A control beside the title, such as Delete; a click on it doesn't open the thread. */
  action?: ReactNode;
};

/**
 * A saved thread in a list: its title, the meta line under it, and the action beside it, if any. A click anywhere on
 * it but the action opens it; from the keyboard, the title is the button that does it.
 */
export function ThreadRow({ id, title, meta, openBusy, busyReason, onOpen, action }: ThreadRowProps) {
  const styles = useStyles();
  const metaId = useId();
  const actionRef = useRef<HTMLDivElement>(null);
  const open = (event: MouseEvent) => {
    if (event.target instanceof Node && actionRef.current?.contains(event.target)) return;
    onOpen();
  };
  return (
    <li className={mergeClasses(styles.row, action !== undefined && styles.withAction)} onClick={open}>
      <DisabledReason disabled={openBusy} reason={busyReason}>
        <Button
          className={mergeClasses(styles.name, openBusy && styles.nameBusy)}
          appearance="transparent"
          disabledFocusable={openBusy}
          data-thread-open={id}
          // While busy, the reason describes it instead.
          {...(openBusy ? {} : { "aria-describedby": metaId })}
        >
          {title}
        </Button>
      </DisabledReason>
      <span id={metaId} className={styles.meta}>
        {meta}
      </span>
      {action !== undefined && (
        <div ref={actionRef} className={styles.action}>
          {action}
        </div>
      )}
    </li>
  );
}
