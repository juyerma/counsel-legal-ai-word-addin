import { Button, makeStyles, MessageBar, MessageBarBody, useRestoreFocusTarget } from "@fluentui/react-components";
import { motion, type Variants } from "motion/react";
import { useCallback, useEffect, useRef, useState, type FocusEvent, type MouseEvent } from "react";
import type { SuggestionActions } from "../../thread/suggestionActions";
import type { RejectNotice, SuggestionStatus, ThreadRun } from "../../thread/threadStore";
import { t } from "../../strings/t";
import { COLLAPSE_S, EASE, ENTER_S, enterFrom, enterVariants, RISE_PX, STAGGER_S } from "../../theme/motion";
import { usePrefersReducedMotion } from "../../theme/reducedMotion";
import { RADIUS_CARD } from "../../theme/tokens";
import { RejectDialog } from "./RejectDialog";
import { SuggestionRow } from "./SuggestionRow";

/** One sweep of the sheen across Apply all. */
const SHEEN_S = 0.9;

const useStyles = makeStyles({
  // The radius is set inline (RADIUS_CARD), where Motion keeps it from stretching while the card resizes.
  card: {
    display: "flex",
    flexDirection: "column",
    overflow: "hidden",
    border: "1px solid var(--c-line)",
    backgroundColor: "var(--c-surface)",
  },
  header: {
    display: "flex",
    flexWrap: "wrap",
    alignItems: "center",
    gap: "6px",
    padding: "8px 8px 8px 14px",
    backgroundColor: "var(--c-soft)",
  },
  count: {
    flexGrow: 1,
    margin: 0,
    color: "var(--c-ink)",
    fontSize: "13px",
    fontWeight: 600,
    lineHeight: "20px",
    fontVariantNumeric: "tabular-nums",
  },
  headerActions: { display: "flex", flexWrap: "wrap", justifyContent: "flex-end", gap: "6px" },
  applyAll: { position: "relative", overflow: "hidden" },
  // A soft band of the button's text colour swept once across it, by transform only.
  sheen: {
    position: "absolute",
    top: 0,
    bottom: 0,
    left: 0,
    width: "50%",
    backgroundImage: "linear-gradient(90deg, transparent, var(--c-on-primary), transparent)",
    opacity: 0.35,
    pointerEvents: "none",
  },
  rows: { listStyleType: "none", margin: 0, padding: 0 },
  notices: { display: "flex", flexDirection: "column", gap: "6px", padding: "0 12px 12px" },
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

/** The card enters like a message and staggers its rows in after it. */
function cardVariants(reduced: boolean): Variants {
  if (reduced) {
    return {
      hidden: { opacity: 0, transition: { duration: 0 } },
      visible: { opacity: 1, transition: { duration: 0, staggerChildren: 0 } },
    };
  }
  return {
    hidden: { opacity: 0, y: RISE_PX },
    visible: { opacity: 1, y: 0, transition: { duration: ENTER_S, ease: EASE, staggerChildren: STAGGER_S } },
  };
}

/** The lines of a reject notice, for the counts that aren't zero. */
function noticeLines(notice: RejectNotice): string[] {
  return (["leftAlone", "unverified", "commentsKept"] as const)
    .filter((key) => notice[key] > 0)
    .map((key) => t(`reject.${key}`, { n: notice[key] }));
}

type Announcement = { text: string; seq: number };

/**
 * What the card's live region says: the suggestions once the run completes, the changes applied once per apply batch,
 * and what a Reject this run couldn't do or a failed one. `seq` makes a repeated text a new announcement.
 */
function useAnnouncement(run: ThreadRun): Announcement | undefined {
  const [announcement, setAnnouncement] = useState<Announcement>();
  const say = useCallback((text: string) => setAnnouncement((a) => ({ text, seq: (a?.seq ?? 0) + 1 })), []);
  const { suggestions, rejectNotice, actionError } = run;

  const ready = run.status === "completed" && suggestions.length > 0;
  const announcedReady = useRef(false);
  useEffect(() => {
    if (!ready || announcedReady.current) return;
    announcedReady.current = true;
    say(t("announce.suggestionsReady", { n: suggestions.length }));
  }, [ready, suggestions.length, say]);

  // A batch is done when nothing is applying any more; it counts what went from applying to applied.
  const statuses = useRef<ReadonlyMap<string, SuggestionStatus>>(new Map());
  const landed = useRef(0);
  useEffect(() => {
    let applying = false;
    for (const { suggestion, status } of suggestions) {
      if (status === "applying") applying = true;
      else if (status === "applied" && statuses.current.get(suggestion.id) === "applying") landed.current += 1;
    }
    statuses.current = new Map(suggestions.map((item) => [item.suggestion.id, item.status]));
    if (applying || landed.current === 0) return;
    say(t("announce.applied", { n: landed.current }));
    landed.current = 0;
  }, [suggestions, say]);

  useEffect(() => {
    if (rejectNotice !== undefined) say(noticeLines(rejectNotice).join(" "));
  }, [rejectNotice, say]);
  useEffect(() => {
    if (actionError !== undefined) say(t(actionError.key));
  }, [actionError, say]);

  return announcement;
}

/** True once, until its sweep ends, when `ready` first holds; never with reduced motion. */
function useSheen(ready: boolean, reduced: boolean): [boolean, () => void] {
  const [on, setOn] = useState(false);
  const swept = useRef(false);
  useEffect(() => {
    if (!ready || swept.current) return;
    swept.current = true;
    if (!reduced) setOn(true);
  }, [ready, reduced]);
  return [on, useCallback(() => setOn(false), [])];
}

export type SuggestionsCardProps = { run: ThreadRun; actions: SuggestionActions };

/**
 * A run's suggestions after its answer: Apply all, then each suggestion with the actions its status allows; once
 * anything was applied, what was applied and discarded, and Reject this run.
 */
export function SuggestionsCard({ run, actions }: SuggestionsCardProps) {
  const styles = useStyles();
  const reduced = usePrefersReducedMotion();
  const restoreFocusTarget = useRestoreFocusTarget();
  const { localId, suggestions } = run;
  const [confirming, setConfirming] = useState(false);
  const [rejecting, setRejecting] = useState(false);
  const rejectButton = useRef<HTMLButtonElement>(null);
  const focusReject = useRef(false);

  const count = (status: SuggestionStatus) => suggestions.filter((item) => item.status === status).length;
  const pending = count("pending");
  const applying = count("applying") > 0;
  const rejectable = suggestions.filter((item) => item.status === "applied" && item.record !== undefined).length;
  // Every status but these comes from an apply.
  const started = suggestions.some((item) => item.status !== "pending" && item.status !== "discarded");
  const streaming = run.status === "starting" || run.status === "streaming";
  const layoutKey = suggestions.map((item) => item.status).join(" ");

  const rejectDisabled = applying || rejecting || rejectable === 0;
  // Something started applying while the dialog was open: it closes, and doesn't come back by itself.
  useEffect(() => {
    if (rejectDisabled) setConfirming(false);
  }, [rejectDisabled]);

  const announcement = useAnnouncement(run);
  const [sheen, endSheen] = useSheen(run.status === "completed" && pending > 0, reduced);

  // Apply all goes away with the last pending suggestion: focus moves on to Reject this run.
  useEffect(() => {
    if (!focusReject.current || rejectButton.current === null) return;
    focusReject.current = false;
    rejectButton.current.focus();
  });

  const applyAll = (event: MouseEvent<HTMLButtonElement>) => {
    if (document.activeElement === event.currentTarget) focusReject.current = true;
    void actions.applyAll(localId);
  };
  const reject = async () => {
    setConfirming(false);
    setRejecting(true);
    try {
      await actions.rejectRun(localId);
    } finally {
      setRejecting(false);
    }
  };
  const leaveCard = (event: FocusEvent<HTMLElement>) => {
    const next = event.relatedTarget;
    if (next instanceof Node && event.currentTarget.contains(next)) return;
    // The pane itself lost focus (the lawyer went to the document): keep the focused suggestion highlighted.
    if (next === null && !document.hasFocus()) return;
    actions.focus(localId, undefined);
  };

  const collapse = { duration: reduced ? 0 : COLLAPSE_S, ease: EASE };
  const layoutProps = { layoutDependency: layoutKey, transition: { layout: collapse } };
  return (
    <motion.div
      className={styles.card}
      role="group"
      aria-label={t("suggestions.label")}
      data-testid="suggestions"
      style={{ borderRadius: RADIUS_CARD }}
      variants={cardVariants(reduced)}
      initial={enterFrom(reduced)}
      animate="visible"
      layout
      {...layoutProps}
      onBlur={leaveCard}
    >
      <motion.div className={styles.header} variants={enterVariants(reduced)} layout="position" {...layoutProps}>
        <p className={styles.count}>
          {started
            ? t("suggestions.summary", { applied: count("applied"), discarded: count("discarded") })
            : t("suggestions.count", { n: suggestions.length })}
        </p>
        <div className={styles.headerActions}>
          {(!started || pending > 0) && (
            <Button
              className={styles.applyAll}
              appearance="primary"
              disabled={pending === 0 || streaming || rejecting}
              onClick={applyAll}
            >
              {t("suggestions.applyAll", { n: pending })}
              {sheen && (
                <motion.span
                  className={styles.sheen}
                  data-testid="sheen"
                  aria-hidden="true"
                  initial={{ x: "-100%" }}
                  animate={{ x: "200%" }}
                  transition={{ duration: SHEEN_S, ease: EASE }}
                  onAnimationComplete={endSheen}
                />
              )}
            </Button>
          )}
          {started && (
            <Button
              ref={rejectButton}
              appearance="secondary"
              disabledFocusable={rejectDisabled}
              onClick={() => setConfirming(true)}
              {...restoreFocusTarget}
            >
              {t("suggestions.rejectRun")}
            </Button>
          )}
        </div>
      </motion.div>
      <ul className={styles.rows}>
        {suggestions.map((item) => (
          <SuggestionRow
            key={item.suggestion.id}
            runLocalId={localId}
            item={item}
            actions={actions}
            layoutKey={layoutKey}
          />
        ))}
      </ul>
      {(run.rejectNotice !== undefined || run.actionError !== undefined) && (
        <motion.div className={styles.notices} layout="position" {...layoutProps}>
          {run.rejectNotice !== undefined && (
            <MessageBar intent="warning" layout="multiline">
              <MessageBarBody>
                {noticeLines(run.rejectNotice).map((line) => (
                  <div key={line}>{line}</div>
                ))}
              </MessageBarBody>
            </MessageBar>
          )}
          {run.actionError !== undefined && (
            <MessageBar intent="error" layout="multiline">
              <MessageBarBody>{t(run.actionError.key)}</MessageBarBody>
            </MessageBar>
          )}
        </motion.div>
      )}
      <div className={styles.visuallyHidden} aria-live="polite" data-testid="suggestions-announcer">
        {announcement !== undefined && <span key={announcement.seq}>{announcement.text}</span>}
      </div>
      <RejectDialog
        open={confirming && !rejectDisabled}
        count={rejectable}
        onConfirm={() => void reject()}
        onDismiss={() => setConfirming(false)}
      />
    </motion.div>
  );
}
