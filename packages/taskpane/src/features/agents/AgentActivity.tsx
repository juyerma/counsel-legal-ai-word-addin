import {
  Button,
  makeStyles,
  MessageBar,
  MessageBarActions,
  MessageBarBody,
  Spinner,
} from "@fluentui/react-components";
import type { Thread, ThreadSummary } from "@counsel/shared";
import { useEffect, useRef, useState } from "react";
import type { ApiClient } from "../../api/apiClient";
import { t } from "../../strings/t";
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

/** The last load of the agent's threads; a failure leaves none. */
type LoadState = { threads?: ThreadSummary[]; loading: boolean; failed: boolean };

export type AgentActivityProps = {
  api: Pick<ApiClient, "listThreads" | "getThread">;
  agentId: string;
  /** The thread shown in Threads: its row shows it there rather than opening it again. */
  currentThreadId: string | undefined;
  /** False while a run is active or an apply or reject is in flight: other threads can't be opened, and say why. */
  canOpen: boolean;
  /** A thread was loaded to be opened in Threads. */
  onOpenThread: (thread: Thread) => void;
  /** The open thread's row was chosen: Threads is to show it. */
  onShowThread: () => void;
  /** The current time, for when the agent last ran in each thread. */
  now?: () => Date;
};

const currentTime = () => new Date();

/**
 * The saved threads the agent ran in, loaded each time it shows: at most 10, each with when the agent last ran there,
 * newest first. A thread opens in Threads.
 */
export function AgentActivity({
  api,
  agentId,
  currentThreadId,
  canOpen,
  onOpenThread,
  onShowThread,
  now = currentTime,
}: AgentActivityProps) {
  const styles = useStyles();
  const root = useRef<HTMLDivElement>(null);
  const empty = useRef<HTMLParagraphElement>(null);
  const retryButton = useRef<HTMLButtonElement>(null);
  const [attempt, setAttempt] = useState(0);
  const [load, setLoad] = useState<LoadState>({ loading: true, failed: false });
  /** The last open couldn't load the thread; the next one clears it. */
  const [openFailed, setOpenFailed] = useState(false);
  const opening = useRef(false);
  /** Cleared on unmount: a thread that loads after Activity closed isn't opened. */
  const mounted = useRef(false);

  useEffect(() => {
    mounted.current = true;
    return () => {
      mounted.current = false;
    };
  }, []);

  // Only the latest load counts.
  const loads = useRef(0);
  /** Retry had focus when its load landed: focus moves on once what loaded shows. */
  const refocus = useRef(false);
  useEffect(() => {
    const request = ++loads.current;
    setLoad((current) => (current.loading ? current : { ...current, loading: true }));
    void api.listThreads({ agentId }).then(
      ({ threads }) => {
        if (request !== loads.current) return;
        refocus.current = retryButton.current !== null && document.activeElement === retryButton.current;
        setLoad({ threads, loading: false, failed: false });
      },
      () => {
        if (request === loads.current) setLoad({ loading: false, failed: true });
      },
    );
  }, [api, agentId, attempt]);

  // Retry goes away with the notice: focus moves on to the first thread, or to "No runs yet.", rather than to the page.
  useEffect(() => {
    if (!refocus.current) return;
    refocus.current = false;
    (root.current?.querySelector<HTMLElement>("[data-thread-open]") ?? empty.current)?.focus();
  }, [load]);

  const open = (thread: ThreadSummary) => {
    if (thread.id === currentThreadId) {
      onShowThread();
      return;
    }
    if (!canOpen || opening.current) return;
    opening.current = true;
    setOpenFailed(false);
    void api
      .getThread(thread.id)
      .then(
        (saved) => {
          if (mounted.current) onOpenThread(saved);
        },
        () => {
          if (mounted.current) setOpenFailed(true);
        },
      )
      .finally(() => {
        opening.current = false;
      });
  };

  const { threads, loading, failed } = load;
  const entries = entriesFor(threads ?? [], agentId);
  const time = now();
  return (
    <div ref={root} className={styles.root}>
      {openFailed && (
        <MessageBar intent="error" layout="multiline">
          <MessageBarBody>{t("agent.activityOpenFailed")}</MessageBarBody>
        </MessageBar>
      )}
      {loading && <Spinner className={styles.status} size="tiny" label={t("agent.activityLoading")} />}
      {failed && (
        <MessageBar intent="error" layout="multiline">
          <MessageBarBody>{t("agent.activityFailed")}</MessageBarBody>
          <MessageBarActions>
            <Button ref={retryButton} disabledFocusable={loading} onClick={() => setAttempt((n) => n + 1)}>
              {t("boot.retry")}
            </Button>
          </MessageBarActions>
        </MessageBar>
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
              onOpen={() => open(thread)}
            />
          ))}
        </ul>
      )}
    </div>
  );
}
