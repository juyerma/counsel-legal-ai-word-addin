import { makeStyles, MessageBar, MessageBarBody, Spinner } from "@fluentui/react-components";
import type { Thread, ThreadSummary } from "@counsel/shared";
import { useCallback, useRef, useState } from "react";
import type { ApiClient } from "../../api/apiClient";
import { t } from "../../strings/t";
import { LoadFailedNotice } from "../shared/LoadFailedNotice";
import { useOpenSavedThread, useSavedThreads } from "../shared/savedThreads";
import { ThreadRow } from "../shared/ThreadRow";
import { timeAgoLabel } from "../shared/timeAgo";

const useStyles = makeStyles({
  root: { display: "flex", flexDirection: "column", gap: "10px" },
  status: { alignSelf: "flex-start" },
  // The rows' text lines up with the page's.
  list: { display: "flex", flexDirection: "column", gap: "2px", margin: "0 -8px", padding: 0, listStyleType: "none" },
  notice: {
    margin: 0,
    color: "var(--c-muted)",
    fontSize: "13px",
    lineHeight: "20px",
    // Focus lands here after a Retry, for screen readers; it isn't a control.
    outlineStyle: "none",
  },
});

/** The most threads listed. */
const ACTIVITY_MAX = 10;

/** A thread the agent ran in, and when its latest run there started (ms since the epoch). */
type Entry = { thread: ThreadSummary; lastRun: number };

/** The threads `agentId` ran in, each with the start of its latest run there, newest first; at most 10. */
function entriesFor(threads: readonly ThreadSummary[], agentId: string): Entry[] {
  return threads
    .flatMap((thread) => {
      const starts = thread.runs.filter((run) => run.agentId === agentId).map((run) => Date.parse(run.startedAt));
      return starts.length === 0 ? [] : [{ thread, lastRun: Math.max(...starts) }];
    })
    .sort((a, b) => b.lastRun - a.lastRun)
    .slice(0, ACTIVITY_MAX);
}

export type AgentActivityProps = {
  api: Pick<ApiClient, "listThreads" | "getThread">;
  agentId: string;
  /** The thread shown in Threads: its row shows it there rather than opening it again. */
  currentThreadId: string | undefined;
  /** False while a run is active or an apply or reject is in flight: other threads can't be opened, and say why. */
  canOpen: boolean;
  /**
   * The Agents tab shows. Each time it shows again, Activity loads again (the agent may have run, or a thread been
   * deleted, meanwhile); a thread that loads while it doesn't show isn't opened.
   */
  shown: boolean;
  /** A thread was loaded to be opened in Threads. */
  onOpenThread: (thread: Thread) => void;
  /** The open thread's row was chosen: Threads is to show it. */
  onShowThread: () => void;
  /**
   * Loads a fresh service config, as the thread's Retry does; rejects while the service is still unavailable. Retry
   * calls it first when the last load found the service gone.
   */
  onReconnect?: () => Promise<void>;
  /** The current time, for when the agent last ran in each thread. */
  now?: () => Date;
};

const currentTime = () => new Date();

/**
 * The saved threads the agent ran in, loaded each time Activity is chosen and each time the Agents tab shows again:
 * at most 10, each with when the agent last ran there, newest first. A thread opens in Threads. A load once the list
 * shows leaves it in place until it lands.
 */
export function AgentActivity({
  api,
  agentId,
  currentThreadId,
  canOpen,
  shown,
  onOpenThread,
  onShowThread,
  onReconnect,
  now = currentTime,
}: AgentActivityProps) {
  const styles = useStyles();
  const root = useRef<HTMLDivElement>(null);
  const empty = useRef<HTMLParagraphElement>(null);
  const listMine = useCallback(() => api.listThreads({ agentId }), [api, agentId]);
  // After a Retry, focus moves on to the first thread, or to "No runs yet.".
  const focusLoaded = useCallback(
    () => (root.current?.querySelector<HTMLElement>("[data-thread-open]") ?? empty.current)?.focus(),
    [],
  );
  const { threads, loading, failed, reload, retry, retryButton } = useSavedThreads(listMine, focusLoaded, onReconnect);
  // Shown again after the Agents tab was away: it loads again.
  const [wasShown, setWasShown] = useState(shown);
  if (shown !== wasShown) {
    setWasShown(shown);
    if (shown) reload();
  }
  /** The last open couldn't load the thread; the next one clears it. */
  const [openFailed, setOpenFailed] = useState(false);
  const open = useOpenSavedThread({
    api,
    currentThreadId,
    canOpen,
    shown,
    onOpen: onOpenThread,
    onCurrent: onShowThread,
    onStart: () => setOpenFailed(false),
    onFailed: () => setOpenFailed(true),
  });

  const entries = entriesFor(threads ?? [], agentId);
  const time = now();
  return (
    <div ref={root} className={styles.root}>
      {openFailed && (
        <MessageBar intent="error" layout="multiline">
          <MessageBarBody>{t("agent.activityOpenFailed")}</MessageBarBody>
        </MessageBar>
      )}
      {loading && threads === undefined && (
        <Spinner className={styles.status} size="tiny" label={t("agent.activityLoading")} />
      )}
      {failed && (
        <LoadFailedNotice
          message={t("agent.activityFailed")}
          retryButton={retryButton}
          retrying={loading}
          onRetry={retry}
        />
      )}
      {threads !== undefined && entries.length === 0 && (
        <p ref={empty} className={styles.notice} tabIndex={-1}>
          {t("agent.activityEmpty")}
        </p>
      )}
      {entries.length > 0 && (
        <ul className={styles.list}>
          {entries.map(({ thread, lastRun }) => (
            <ThreadRow
              key={thread.id}
              id={thread.id}
              title={thread.title}
              meta={timeAgoLabel(new Date(lastRun), time)}
              openBusy={!canOpen && thread.id !== currentThreadId}
              busyReason={t("agent.runBusy")}
              onOpen={() => open(thread.id)}
            />
          ))}
        </ul>
      )}
    </div>
  );
}
