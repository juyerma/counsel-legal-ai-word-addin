import {
  Button,
  makeStyles,
  mergeClasses,
  MessageBar,
  MessageBarActions,
  MessageBarBody,
  Spinner,
  tokens,
  Tooltip,
  useRestoreFocusTarget,
} from "@fluentui/react-components";
import { ArrowLeft20Regular, Delete20Regular } from "@fluentui/react-icons";
import type { Thread, ThreadSummary } from "@counsel/shared";
import { useEffect, useId, useRef, useState, type KeyboardEvent, type MouseEvent } from "react";
import { isNotFound, type ApiClient } from "../../api/apiClient";
import { t, type StringKey } from "../../strings/t";
import { DisabledReason } from "../shared/DisabledReason";
import { timeAgo } from "../shared/timeAgo";
import { DeleteThreadDialog } from "./DeleteThreadDialog";

const useStyles = makeStyles({
  // The panel scrolls edge to edge, so its scrollbar sits at the pane's edge.
  root: {
    display: "flex",
    flexDirection: "column",
    gap: "10px",
    flexGrow: 1,
    minHeight: 0,
    margin: "0 -12px",
    padding: "0 12px 12px",
    overflowY: "auto",
  },
  // Back's icon lines up with the rows' text.
  header: { display: "flex", alignItems: "center", gap: "4px", marginLeft: "-6px" },
  back: { flexShrink: 0, minWidth: "32px", width: "32px", height: "32px" },
  title: {
    margin: 0,
    fontFamily: "var(--c-serif)",
    fontSize: "22px",
    fontWeight: tokens.fontWeightRegular,
    lineHeight: "28px",
    color: "var(--c-ink)",
    // Focus lands here when History opens, for screen readers; it isn't a control.
    outlineStyle: "none",
  },
  status: { alignSelf: "flex-start" },
  section: { display: "flex", flexDirection: "column", gap: "2px" },
  heading: { margin: "6px 0 2px", color: "var(--c-muted)", fontSize: "12px", fontWeight: 600, lineHeight: "16px" },
  list: { display: "flex", flexDirection: "column", gap: "2px", margin: 0, padding: 0, listStyleType: "none" },
  notice: { margin: "8px 0", color: "var(--c-muted)", fontSize: "13px", lineHeight: "20px" },
  // The title shares its line with Delete; the runs and time run under it.
  row: {
    display: "grid",
    gridTemplateColumns: "minmax(0, 1fr) 32px",
    columnGap: "10px",
    rowGap: "2px",
    alignItems: "center",
    padding: "8px",
    borderRadius: "var(--c-radius-btn)",
    cursor: "pointer",
    ":hover": { backgroundColor: "var(--c-soft)" },
    ":focus-within": { backgroundColor: "var(--c-soft)" },
  },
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
  delete: { minWidth: "32px", width: "32px", height: "32px" },
});

/** The most threads of other documents listed. */
const RECENT_MAX = 20;

const byNewest = (a: ThreadSummary, b: ThreadSummary) => Date.parse(b.updatedAt) - Date.parse(a.updatedAt);

/** The last load of the threads; a failure leaves none. */
type LoadState = { threads?: ThreadSummary[]; loading: boolean; failed: boolean };

type HistoryRowProps = {
  thread: ThreadSummary;
  now: Date;
  /** Opening it has to wait: it is disabled, with the reason. */
  openBusy: boolean;
  /** Deleting it has to wait: it is disabled, with the reason. */
  deleteBusy: boolean;
  onOpen: (thread: ThreadSummary) => void;
  onDelete: (thread: ThreadSummary) => void;
};

/**
 * A saved thread: its title, then how many runs it has and when it last changed, with Delete beside it. A click
 * anywhere on it but Delete opens it; from the keyboard, the title is the button that does it.
 */
function HistoryRow({ thread, now, openBusy, deleteBusy, onOpen, onDelete }: HistoryRowProps) {
  const styles = useStyles();
  const metaId = useId();
  const action = useRef<HTMLDivElement>(null);
  const restoreFocusTarget = useRestoreFocusTarget();
  const open = (event: MouseEvent) => {
    if (event.target instanceof Node && action.current?.contains(event.target)) return;
    onOpen(thread);
  };
  return (
    <li className={styles.row} onClick={open}>
      <DisabledReason disabled={openBusy} reason={t("history.busy")}>
        <Button
          className={mergeClasses(styles.name, openBusy && styles.nameBusy)}
          appearance="transparent"
          disabledFocusable={openBusy}
          data-thread-open={thread.id}
          // While busy, the reason describes it instead.
          {...(openBusy ? {} : { "aria-describedby": metaId })}
        >
          {thread.title}
        </Button>
      </DisabledReason>
      <span id={metaId} className={styles.meta}>
        {t("history.runs", { n: thread.runs.length, time: timeAgo(new Date(thread.updatedAt), now) })}
      </span>
      <div ref={action} className={styles.action}>
        <DisabledReason disabled={deleteBusy} reason={t("history.busy")}>
          <Button
            className={styles.delete}
            appearance="subtle"
            icon={<Delete20Regular />}
            aria-label={t("history.delete", { title: thread.title })}
            disabledFocusable={deleteBusy}
            onClick={() => onDelete(thread)}
            {...restoreFocusTarget}
          />
        </DisabledReason>
      </div>
    </li>
  );
}

export type HistoryPanelProps = {
  api: Pick<ApiClient, "listThreads" | "getThread" | "deleteThread">;
  /** The document's key: its threads are listed first. Undefined when it has none: every thread is recent. */
  docKey: string | undefined;
  /** The thread shown in Threads: its row closes History rather than opening it again. */
  currentThreadId: string | undefined;
  /**
   * False while a run is active or an apply or reject is in flight: other threads can't be opened, nor the open one
   * deleted, and each says why.
   */
  canOpen: boolean;
  /** A thread was loaded to be shown in Threads. */
  onOpen: (thread: Thread) => void;
  /** A saved thread was deleted (or was already gone). */
  onDeleted: (id: string) => void;
  onClose: () => void;
  /** The current time, for when each thread last changed. */
  now?: () => Date;
};

const currentTime = () => new Date();

/**
 * The saved threads, loaded each time History opens: this document's ("This document") and then, at most 20, the
 * others ("Recent"), each newest first. A thread opens in Threads; Delete asks first. Back, or Esc, closes it; Esc
 * goes no further, so it never also stops a run. Focus moves to the title when it opens.
 */
export function HistoryPanel({
  api,
  docKey,
  currentThreadId,
  canOpen,
  onOpen,
  onDeleted,
  onClose,
  now = currentTime,
}: HistoryPanelProps) {
  const styles = useStyles();
  const titleId = useId();
  const mineId = useId();
  const recentId = useId();
  const root = useRef<HTMLElement>(null);
  const title = useRef<HTMLHeadingElement>(null);
  const retryButton = useRef<HTMLButtonElement>(null);
  const [attempt, setAttempt] = useState(0);
  const [load, setLoad] = useState<LoadState>({ loading: true, failed: false });
  /** What the last open or delete couldn't do; the next one clears it. */
  const [notice, setNotice] = useState<StringKey>();
  const [confirming, setConfirming] = useState<ThreadSummary>();
  const [deleting, setDeleting] = useState(false);
  const opening = useRef(false);
  /** Cleared on unmount: a thread that loads after History closed isn't opened. */
  const mounted = useRef(false);

  useEffect(() => {
    mounted.current = true;
    title.current?.focus();
    return () => {
      mounted.current = false;
    };
  }, []);

  // Only the latest load counts.
  const loads = useRef(0);
  useEffect(() => {
    const request = ++loads.current;
    setLoad((current) => (current.loading ? current : { ...current, loading: true }));
    void api.listThreads().then(
      ({ threads }) => {
        if (request !== loads.current) return;
        // Retry goes away with the notice: focus moves on to the title rather than falling to the page.
        if (retryButton.current !== null && document.activeElement === retryButton.current) title.current?.focus();
        setLoad({ threads, loading: false, failed: false });
      },
      () => {
        if (request === loads.current) setLoad({ loading: false, failed: true });
      },
    );
  }, [api, attempt]);

  const open = (thread: ThreadSummary) => {
    if (thread.id === currentThreadId) {
      onClose();
      return;
    }
    if (!canOpen || opening.current) return;
    opening.current = true;
    setNotice(undefined);
    void api
      .getThread(thread.id)
      .then(
        (saved) => {
          if (mounted.current) onOpen(saved);
        },
        () => {
          if (mounted.current) setNotice("history.openFailed");
        },
      )
      .finally(() => {
        opening.current = false;
      });
  };

  const isDeleteBusy = (thread: ThreadSummary) => thread.id === currentThreadId && !canOpen;
  const askDelete = (thread: ThreadSummary) => {
    if (!isDeleteBusy(thread)) setConfirming(thread);
  };

  /** The row deleted goes: focus moves on to the next thread's title, else the one before, else the panel's title. */
  const focusPast = (id: string) => {
    const titles = Array.from(root.current?.querySelectorAll<HTMLElement>("[data-thread-open]") ?? []);
    const index = titles.findIndex((el) => el.dataset.threadOpen === id);
    const next = index === -1 ? undefined : (titles[index + 1] ?? titles[index - 1]);
    (next ?? title.current)?.focus();
  };

  const confirmDelete = async () => {
    const thread = confirming;
    if (thread === undefined || deleting) return;
    setDeleting(true);
    setNotice(undefined);
    try {
      await api.deleteThread(thread.id);
    } catch (error) {
      // Already gone (deleted from another pane, say): as good as deleted.
      if (!isNotFound(error)) {
        setDeleting(false);
        setConfirming(undefined);
        setNotice("history.deleteFailed");
        return;
      }
    }
    onDeleted(thread.id);
    if (!mounted.current) return;
    // Out of the dialog before it closes, so it doesn't hand focus back to the row that goes.
    focusPast(thread.id);
    setLoad((current) => ({ ...current, threads: current.threads?.filter(({ id }) => id !== thread.id) }));
    setDeleting(false);
    setConfirming(undefined);
  };

  const closeOnEscape = (event: KeyboardEvent) => {
    if (event.key !== "Escape" || event.defaultPrevented) return;
    // Handled here, so the composer's Esc never also stops a run.
    event.preventDefault();
    onClose();
  };

  const { threads, loading, failed } = load;
  const sorted = [...(threads ?? [])].sort(byNewest);
  const mine = docKey === undefined ? [] : sorted.filter((thread) => thread.docKey === docKey);
  const recent = sorted.filter((thread) => docKey === undefined || thread.docKey !== docKey).slice(0, RECENT_MAX);
  const time = now();
  const renderList = (list: readonly ThreadSummary[], labelledBy: string) => (
    <ul className={styles.list} aria-labelledby={labelledBy}>
      {list.map((thread) => (
        <HistoryRow
          key={thread.id}
          thread={thread}
          now={time}
          openBusy={!canOpen && thread.id !== currentThreadId}
          deleteBusy={isDeleteBusy(thread)}
          onOpen={open}
          onDelete={askDelete}
        />
      ))}
    </ul>
  );

  return (
    <section ref={root} className={styles.root} aria-labelledby={titleId} onKeyDown={closeOnEscape}>
      <div className={styles.header}>
        <Tooltip content={t("history.back")} relationship="label">
          <Button className={styles.back} appearance="subtle" icon={<ArrowLeft20Regular />} onClick={onClose} />
        </Tooltip>
        <h2 ref={title} id={titleId} className={styles.title} tabIndex={-1}>
          {t("history.title")}
        </h2>
      </div>
      {notice !== undefined && (
        <MessageBar intent="error" layout="multiline">
          <MessageBarBody>{t(notice)}</MessageBarBody>
        </MessageBar>
      )}
      {loading && <Spinner className={styles.status} size="tiny" label={t("history.loading")} />}
      {failed && (
        <MessageBar intent="error" layout="multiline">
          <MessageBarBody>{t("history.failed")}</MessageBarBody>
          <MessageBarActions>
            <Button ref={retryButton} disabledFocusable={loading} onClick={() => setAttempt((n) => n + 1)}>
              {t("boot.retry")}
            </Button>
          </MessageBarActions>
        </MessageBar>
      )}
      {threads !== undefined && threads.length === 0 && <p className={styles.notice}>{t("history.empty")}</p>}
      {mine.length > 0 && (
        <section className={styles.section}>
          <h3 id={mineId} className={styles.heading}>
            {t("history.thisDocument")}
          </h3>
          {renderList(mine, mineId)}
        </section>
      )}
      {recent.length > 0 && (
        <section className={styles.section}>
          <h3 id={recentId} className={styles.heading}>
            {t("history.recent")}
          </h3>
          {renderList(recent, recentId)}
        </section>
      )}
      <DeleteThreadDialog
        open={confirming !== undefined}
        deleting={deleting}
        onConfirm={() => void confirmDelete()}
        onDismiss={() => setConfirming(undefined)}
      />
    </section>
  );
}
