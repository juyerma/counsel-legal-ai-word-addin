import { Button, makeStyles, mergeClasses, MessageBar, MessageBarBody, Tooltip } from "@fluentui/react-components";
import { ChevronLeft16Regular, ChevronRight16Regular, Dismiss16Regular } from "@fluentui/react-icons";
import type { QuestionAnswer } from "@counsel/shared";
import { motion } from "motion/react";
import { useEffect, useId, useRef, useState, type KeyboardEvent } from "react";
import { t } from "../../strings/t";
import { EASE, QUESTION_RISE_PX, QUESTION_RISE_S } from "../../theme/motion";
import { usePrefersReducedMotion } from "../../theme/reducedMotion";
import { openQuestions, QUESTION_FAILED_KEY, type RunQuestion, type ThreadRun } from "../../thread/threadStore";
import { isImeKey } from "../composer/Composer";

/** The longest typed answer the service takes. */
const MAX_TEXT = 2000;

const useStyles = makeStyles({
  card: {
    display: "flex",
    flexDirection: "column",
    flexShrink: 0,
    gap: "8px",
    padding: "6px 10px 8px",
    border: "1px solid var(--c-line)",
    borderRadius: "var(--c-radius-card)",
    backgroundColor: "var(--c-surface)",
    boxShadow: "0 1px 2px rgba(0, 0, 0, 0.04)",
  },
  header: { display: "flex", alignItems: "center", gap: "2px", margin: "0 -4px" },
  position: {
    color: "var(--c-muted)",
    fontSize: "12px",
    lineHeight: "16px",
    fontVariantNumeric: "tabular-nums",
  },
  spacer: { flexGrow: 1 },
  prompt: {
    margin: "0 2px",
    color: "var(--c-ink)",
    fontSize: "13px",
    fontWeight: 600,
    lineHeight: "20px",
    overflowWrap: "anywhere",
  },
  list: { display: "flex", flexDirection: "column", gap: "2px", outlineStyle: "none" },
  row: {
    display: "flex",
    alignItems: "center",
    gap: "8px",
    minHeight: "32px",
    padding: "6px 8px",
    boxSizing: "border-box",
    borderRadius: "var(--c-radius-btn)",
    color: "var(--c-ink)",
    fontSize: "13px",
    lineHeight: "20px",
  },
  option: { cursor: "pointer", ":hover": { backgroundColor: "var(--c-soft)" } },
  // Not by colour alone: the active row is also outlined in ink (an outline survives forced colours).
  active: { backgroundColor: "var(--c-soft)", outline: "2px solid var(--c-ink)", outlineOffset: "-2px" },
  other: {
    cursor: "text",
    ":focus-within": { backgroundColor: "var(--c-soft)", outline: "2px solid var(--c-ink)", outlineOffset: "-2px" },
  },
  number: { flexShrink: 0, minWidth: "16px", color: "var(--c-muted)", fontVariantNumeric: "tabular-nums" },
  label: { minWidth: 0, overflowWrap: "anywhere" },
  field: {
    flexGrow: 1,
    minWidth: 0,
    margin: 0,
    padding: 0,
    border: "none",
    outlineStyle: "none",
    backgroundColor: "transparent",
    color: "var(--c-ink)",
    fontFamily: "inherit",
    fontSize: "13px",
    lineHeight: "20px",
    "::placeholder": { color: "var(--c-muted)", opacity: 1 },
  },
  footer: { display: "flex", justifyContent: "flex-end" },
});

/** The question `shownId` while it's open; otherwise the next open one after it, wrapping round. */
function currentQuestion(run: ThreadRun, shownId: string | undefined): RunQuestion | undefined {
  const at = Math.max(0, run.questions.findIndex((q) => q.questionId === shownId));
  const isOpen = (q: RunQuestion) => q.status === "open";
  return run.questions.slice(at).find(isOpen) ?? run.questions.slice(0, at).find(isOpen);
}

/**
 * Whether the card may take focus as it appears: the pane has focus and the lawyer isn't busy in it (focus is on
 * nothing, or on an empty text field such as the composer just after sending). Typing in the composer goes on.
 */
function mayTakeFocus(): boolean {
  if (!document.hasFocus()) return false;
  const focused = document.activeElement;
  if (focused === null || focused === document.body) return true;
  return (focused instanceof HTMLTextAreaElement || focused instanceof HTMLInputElement) && focused.value === "";
}

export type QuestionCardProps = {
  /** A streaming run with an open question. */
  run: ThreadRun;
  onAnswer: (questionId: string, answer: QuestionAnswer) => void;
  onSkipAll: () => void;
};

/**
 * The run's open clarifying questions, one at a time, above the composer: "‹ 1 of 2 ›", the prompt, its numbered
 * options and, when it allows one, a typed answer. ↑↓ move, Enter chooses (or sends the typed text), Esc or Skip skips
 * the question, and close skips them all. After an answer the card shows the next open question.
 */
export function QuestionCard({ run, onAnswer, onSkipAll }: QuestionCardProps) {
  const styles = useStyles();
  const reduced = usePrefersReducedMotion();
  const ids = useId();
  const root = useRef<HTMLDivElement>(null);
  const listbox = useRef<HTMLDivElement>(null);
  const field = useRef<HTMLInputElement>(null);
  const [shownId, setShownId] = useState<string>();
  /** The active row and the typed text, for the question they belong to. */
  const [draft, setDraft] = useState<{ questionId: string; active: number; text: string }>();
  const [listFocused, setListFocused] = useState(false);
  /** An answer was given from inside the card: the next question keeps focus. */
  const keepFocus = useRef(false);

  const question = currentQuestion(run, shownId);
  const questionId = question?.questionId;
  const focusQuestion = () => (listbox.current ?? field.current)?.focus();

  useEffect(() => {
    if (mayTakeFocus()) focusQuestion();
  }, []);

  useEffect(() => {
    if (!keepFocus.current) return;
    keepFocus.current = false;
    focusQuestion();
  }, [questionId]);

  if (question === undefined) return null;

  const { options, allowFreeText } = question;
  const own = draft?.questionId === question.questionId ? draft : undefined;
  /** The typed answer's row comes after the options. */
  const fieldRow = allowFreeText ? options.length : -1;
  const active = own?.active ?? 0;
  const text = own?.text ?? "";
  const setActive = (next: number) => setDraft({ questionId: question.questionId, active: next, text });
  const promptId = `${ids}-prompt`;
  const optionId = (index: number) => `${ids}-option-${index}`;

  const open = openQuestions(run);
  const at = open.indexOf(question);
  const previous = open[at - 1];
  const next = open[at + 1];

  const answer = (value: QuestionAnswer) => {
    keepFocus.current = root.current?.contains(document.activeElement) ?? false;
    setShownId(question.questionId);
    onAnswer(question.questionId, value);
  };

  const onListKeyDown = (event: KeyboardEvent<HTMLDivElement>) => {
    switch (event.key) {
      case "ArrowDown":
        event.preventDefault();
        if (active + 1 === fieldRow) {
          setActive(fieldRow);
          field.current?.focus();
        } else {
          setActive(Math.min(active + 1, options.length - 1));
        }
        return;
      case "ArrowUp":
        event.preventDefault();
        setActive(Math.max(active - 1, 0));
        return;
      case "Enter": {
        event.preventDefault();
        const option = options[active];
        if (option !== undefined) answer({ optionId: option.id });
        return;
      }
    }
  };

  const onFieldKeyDown = (event: KeyboardEvent<HTMLInputElement>) => {
    if (isImeKey(event.nativeEvent)) return;
    if (event.key === "ArrowUp" && options.length > 0) {
      event.preventDefault();
      setActive(options.length - 1);
      listbox.current?.focus();
    } else if (event.key === "Enter") {
      event.preventDefault();
      const typed = text.trim();
      if (typed !== "") answer({ text: typed });
    }
  };

  const onKeyDown = (event: KeyboardEvent<HTMLDivElement>) => {
    if (event.key !== "Escape" || isImeKey(event.nativeEvent)) return;
    // Esc here skips the question; the composer's Esc, which stops the run, mustn't see it.
    event.preventDefault();
    event.stopPropagation();
    answer({ skipped: true });
  };

  return (
    <motion.div
      ref={root}
      className={styles.card}
      data-testid="question-card"
      initial={reduced ? false : { opacity: 0, y: QUESTION_RISE_PX }}
      animate={{ opacity: 1, y: 0 }}
      transition={{ duration: QUESTION_RISE_S, ease: EASE }}
      onKeyDown={onKeyDown}
    >
      <div className={styles.header}>
        <Tooltip content={t("question.previous")} relationship="label">
          <Button
            appearance="subtle"
            icon={<ChevronLeft16Regular />}
            disabledFocusable={previous === undefined}
            onClick={() => previous !== undefined && setShownId(previous.questionId)}
          />
        </Tooltip>
        <span className={styles.position}>{t("question.of", { index: question.index, total: question.total })}</span>
        <Tooltip content={t("question.next")} relationship="label">
          <Button
            appearance="subtle"
            icon={<ChevronRight16Regular />}
            disabledFocusable={next === undefined}
            onClick={() => next !== undefined && setShownId(next.questionId)}
          />
        </Tooltip>
        <span className={styles.spacer} />
        <Tooltip content={t("question.skipAll")} relationship="label">
          <Button appearance="subtle" icon={<Dismiss16Regular />} onClick={onSkipAll} />
        </Tooltip>
      </div>
      <p id={promptId} className={styles.prompt} aria-live="polite">
        {question.prompt}
      </p>
      {options.length > 0 && (
        <div
          ref={listbox}
          role="listbox"
          tabIndex={0}
          aria-labelledby={promptId}
          aria-activedescendant={active < options.length ? optionId(active) : undefined}
          className={styles.list}
          onKeyDown={onListKeyDown}
          onFocus={() => {
            setListFocused(true);
            if (active >= options.length) setActive(options.length - 1);
          }}
          onBlur={() => setListFocused(false)}
        >
          {options.map((option, index) => (
            <div
              key={option.id}
              id={optionId(index)}
              role="option"
              aria-selected={index === active}
              className={mergeClasses(styles.row, styles.option, listFocused && index === active && styles.active)}
              onClick={() => answer({ optionId: option.id })}
            >
              <span className={styles.number} aria-hidden="true">{`${index + 1}.`}</span>
              <span className={styles.label}>{option.label}</span>
            </div>
          ))}
        </div>
      )}
      {allowFreeText && (
        <label className={mergeClasses(styles.row, styles.other)}>
          <span className={styles.number} aria-hidden="true">{`${fieldRow + 1}.`}</span>
          <input
            ref={field}
            className={styles.field}
            type="text"
            value={text}
            maxLength={MAX_TEXT}
            aria-label={t("question.other")}
            placeholder={t("question.other")}
            onChange={(event) =>
              setDraft({ questionId: question.questionId, active: fieldRow, text: event.target.value })
            }
            onFocus={() => setActive(fieldRow)}
            onKeyDown={onFieldKeyDown}
          />
        </label>
      )}
      {run.actionError?.key === QUESTION_FAILED_KEY && (
        <MessageBar intent="error" layout="multiline">
          <MessageBarBody>{t(QUESTION_FAILED_KEY)}</MessageBarBody>
        </MessageBar>
      )}
      <div className={styles.footer}>
        <Button appearance="subtle" onClick={() => answer({ skipped: true })}>
          {t("question.skip")}
        </Button>
      </div>
    </motion.div>
  );
}
