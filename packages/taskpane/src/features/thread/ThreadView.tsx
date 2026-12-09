import { makeStyles } from "@fluentui/react-components";
import type { WordDocumentPort } from "@counsel/office-gateway";
import { useCallback, useLayoutEffect, useRef, type RefObject } from "react";
import { useStore, type StoreApi } from "zustand";
import type { SuggestionActions } from "../../thread/suggestionActions";
import type { ThreadRun, ThreadState } from "../../thread/threadStore";
import { t } from "../../strings/t";
import { EmptyState } from "./EmptyState";
import { injectionDetail, injectionMessage } from "./InjectionBanner";
import { RunBlock } from "./RunBlock";

const useStyles = makeStyles({
  root: { display: "flex", flexDirection: "column", flexGrow: 1, minHeight: 0 },
  // Focusable, so the keyboard can scroll it: WebKit (Word on Mac) doesn't focus scroll containers by itself.
  scroller: {
    flexGrow: 1,
    minHeight: 0,
    overflowY: "auto",
    padding: "4px 14px 16px",
    ":focus-visible": { outline: "2px solid var(--c-ink)", outlineOffset: "-2px" },
  },
  runs: { display: "flex", flexDirection: "column", gap: "28px" },
  title: {
    margin: "0 0 12px",
    color: "var(--c-muted)",
    fontSize: "12px",
    fontWeight: 600,
    lineHeight: "16px",
    overflowWrap: "anywhere",
  },
  visuallyHidden: {
    position: "absolute",
    width: "1px",
    height: "1px",
    margin: "-1px",
    padding: 0,
    overflow: "hidden",
    clip: "rect(0 0 0 0)",
    whiteSpace: "nowrap",
    border: 0,
  },
});

/** Within this distance of the bottom, the thread counts as scrolled to the end and follows new content. */
const FOLLOW_SLACK_PX = 24;

/**
 * Keeps the thread scrolled to its newest content unless the lawyer scrolled up; a new run scrolls back down to the
 * lawyer's message. Returns the scroll handler.
 */
function useFollowContent(ref: RefObject<HTMLElement>, runs: readonly ThreadRun[]): () => void {
  const following = useRef(true);
  const runCount = useRef(runs.length);
  useLayoutEffect(() => {
    const el = ref.current;
    if (el === null) return;
    if (runs.length > runCount.current) following.current = true;
    runCount.current = runs.length;
    if (following.current) el.scrollTop = el.scrollHeight;
  }, [ref, runs]);
  return useCallback(() => {
    const el = ref.current;
    if (el === null) return;
    following.current = el.scrollHeight - el.scrollTop - el.clientHeight <= FOLLOW_SLACK_PX;
  }, [ref]);
}

/**
 * What the live region says about the last run: its banner about instructions in the document while it is under way
 * (so never for a reopened run), then once it completes or stops. Each is said once per run.
 */
function announcement(run: ThreadRun | undefined): string {
  if (run?.status === "completed") return t("ask.ready");
  if (run?.status === "cancelled") return t("run.cancelled");
  if (run?.status !== "starting" && run?.status !== "streaming") return "";
  const detail = injectionDetail(run.warnings);
  return detail === undefined ? "" : injectionMessage(detail);
}

export type ThreadViewProps = {
  store: StoreApi<ThreadState>;
  actions: SuggestionActions;
  doc: Pick<WordDocumentPort, "selectCitation">;
  /** A prompt pill was picked in the empty state. */
  onPickPrompt?: (prompt: string) => void;
};

const ignorePrompt = () => undefined;

/** The thread's title and its runs, oldest first, or the empty state before the first. */
export function ThreadView({ store, actions, doc, onPickPrompt = ignorePrompt }: ThreadViewProps) {
  const styles = useStyles();
  const runs = useStore(store, (s) => s.runs);
  const title = useStore(store, (s) => s.title);
  const scroller = useRef<HTMLElement>(null);
  const onScroll = useFollowContent(scroller, runs);
  const said = announcement(runs.at(-1));
  return (
    <div className={styles.root}>
      <section
        ref={scroller}
        className={styles.scroller}
        aria-label={t("thread.label")}
        tabIndex={0}
        onScroll={onScroll}
      >
        {runs.length === 0 ? (
          <EmptyState onPick={onPickPrompt} />
        ) : (
          <>
            {title !== undefined && <h2 className={styles.title}>{title}</h2>}
            <div className={styles.runs}>
              {runs.map((run) => (
                <RunBlock key={run.localId} run={run} actions={actions} doc={doc} />
              ))}
            </div>
          </>
        )}
      </section>
      <div className={styles.visuallyHidden} role="status" aria-live="polite">
        {said}
      </div>
    </div>
  );
}
