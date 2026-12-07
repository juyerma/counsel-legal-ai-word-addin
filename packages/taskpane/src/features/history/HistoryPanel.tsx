import {
  Button,
  makeStyles,
  MessageBar,
  MessageBarBody,
  Spinner,
  tokens,
  Tooltip,
  useRestoreFocusTarget,
} from "@fluentui/react-components";
import { ArrowLeft20Regular, Delete20Regular } from "@fluentui/react-icons";
import type { Thread, ThreadsResponse, ThreadSummary } from "@counsel/shared";
import { useCallback, useEffect, useId, useRef, useState, type KeyboardEvent } from "react";
import { isNotFound, type ApiClient } from "../../api/apiClient";
import { t, type StringKey } from "../../strings/t";
import { DisabledReason } from "../shared/DisabledReason";
import { LoadFailedNotice } from "../shared/LoadFailedNotice";
import { useOpenSavedThread, useSavedThreads } from "../shared/savedThreads";
import { ThreadRow } from "../shared/ThreadRow";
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
  delete: { minWidth: "32px", width: "32px", height: "32px" },
});

/** The most threads of other documents listed. */
const RECENT_MAX = 20;

const byNewest = (a: ThreadSummary, b: ThreadSummary) => Date.parse(b.updatedAt) - Date.parse(a.updatedAt);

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
  const restoreFocusTarget = useRestoreFocusTarget();
  return (
    <ThreadRow
      id={thread.id}
      title={thread.title}
      meta={t("history.runs", { n: thread.runs.length, time: timeAgo(new Date(thread.updatedAt), now) })}
      openBusy={openBusy}
      busyReason={t("history.busy")}
      onOpen={() => onOpen(thread)}
      action={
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
      }
    />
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
  /**
   * Loads a fresh service config, as the thread's Retry does; rejects while the service is still unavailable. Retry
   * calls it first when the last load found the service gone.
   */
  onReconnect?: () => Promise<void>;
  /** The current time, for when each thread last changed. */
  now?: () => Date;
};

const currentTime = () => new Date();

/**
 * The saved threads, loaded each time History opens: this document's ("This document", listed by its key) and then,
 * at most 20, the others ("Recent", from every document's), each newest first. Either list failing to load is a failed
 * load. A thread opens in Threads; Delete asks first. Back, or Esc, closes it; Esc goes no further, so it never also
 * stops a run. Focus moves to the title when it opens.
 */
export function HistoryPanel({
  api,
  docKey,
  currentThreadId,
  canOpen,
  onOpen,
  onDeleted,
  onClose,
  onReconnect,
  now = currentTime,
}: HistoryPanelProps) {
  const styles = useStyles();
  const titleId = useId();
  const mineId = useId();
  const recentId = useId();
  const root = useRef<HTMLElement>(null);
  const title = useRef<HTMLHeadingElement>(null);
  // The service lists only the most recently updated threads, so this document's are listed on their own.
  const listAll = useCallback(async (): Promise<ThreadsResponse> => {
    const [mine, all] = await Promise.all([
      docKey === undefined ? undefined : api.listThreads({ docKey }),
      api.listThreads(),
    ]);
    const byId = new Map([...(mine?.threads ?? []), ...all.threads].map((thread) => [thread.id, thread]));
    return { threads: [...byId.values()] };
  }, [api, docKey]);
  // After a Retry, focus moves on to the title.
  const focusTitle = useCallback(() => title.current?.focus(), []);
  const { threads, loading, failed, retry, remove, retryButton } = useSavedThreads(listAll, focusTitle, onReconnect);
  /** What the last open or delete couldn't do; the next one clears it. */
  const [notice, setNotice] = useState<StringKey>();
  const [confirming, setConfirming] = useState<ThreadSummary>();
  const [deleting, setDeleting] = useState(false);
  /** Cleared on unmount: a delete that lands after History closed changes nothing here. */
  const mounted = useRef(false);

  useEffect(() => {
    mounted.current = true;
    title.current?.focus();
    return () => {
      mounted.current = false;
    };
  }, []);

  const open = useOpenSavedThread({
    api,
    currentThreadId,
    canOpen,
    onOpen,
    onCurrent: onClose,
    onStart: () => setNotice(undefined),
    onFailed: () => setNotice("history.openFailed"),
  });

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
    remove(thread.id);
    setDeleting(false);
    setConfirming(undefined);
  };

  const closeOnEscape = (event: KeyboardEvent) => {
    if (event.key !== "Escape" || event.defaultPrevented) return;
    // Handled here, so the composer's Esc never also stops a run.
    event.preventDefault();
    onClose();
  };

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
          onOpen={({ id }) => open(id)}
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
        <LoadFailedNotice
          message={t("history.failed")}
          retryButton={retryButton}
          retrying={loading}
          onRetry={retry}
        />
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
