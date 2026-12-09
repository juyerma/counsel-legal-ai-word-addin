import { makeStyles, MessageBar, MessageBarBody } from "@fluentui/react-components";
import type { WordDocumentPort } from "@counsel/office-gateway";
import { motion } from "motion/react";
import type { SuggestionActions } from "../../thread/suggestionActions";
import type { RunError, RunQuestion, ThreadRun } from "../../thread/threadStore";
import { t } from "../../strings/t";
import { enterFrom, enterVariants, staggerVariants } from "../../theme/motion";
import { usePrefersReducedMotion } from "../../theme/reducedMotion";
import { AgentChip } from "../composer/AgentChip";
import { SourceChip } from "../composer/SourceChip";
import { SuggestionsCard } from "../suggestions/SuggestionsCard";
import { Answer } from "./Answer";
import { InjectionBanner } from "./InjectionBanner";
import { StepsList } from "./StepsList";

const useStyles = makeStyles({
  root: { display: "flex", flexDirection: "column", gap: "14px" },
  message: {
    alignSelf: "flex-end",
    display: "flex",
    flexDirection: "column",
    alignItems: "flex-start",
    gap: "6px",
    maxWidth: "88%",
    padding: "10px 12px",
    boxSizing: "border-box",
    borderRadius: "var(--c-radius-card)",
    backgroundColor: "var(--c-soft)",
  },
  chips: { display: "flex", flexWrap: "wrap", gap: "6px", maxWidth: "100%" },
  prompt: {
    margin: 0,
    color: "var(--c-ink)",
    fontSize: "13px",
    lineHeight: "20px",
    whiteSpace: "pre-wrap",
    overflowWrap: "anywhere",
  },
  notice: { margin: 0, color: "var(--c-muted)", fontSize: "12px", lineHeight: "16px" },
  answers: {
    listStyleType: "none",
    margin: 0,
    padding: 0,
    display: "flex",
    flexDirection: "column",
    gap: "4px",
    color: "var(--c-muted)",
    fontSize: "12px",
    lineHeight: "16px",
    overflowWrap: "anywhere",
  },
});

/** What the lawyer answered: the option's label, the typed text, or "Skipped". */
function answerText({ answer, options }: RunQuestion): string {
  if (answer === undefined || "skipped" in answer) return t("question.skipped");
  if ("text" in answer) return answer.text;
  return options.find((option) => option.id === answer.optionId)?.label ?? answer.optionId;
}

function RunErrorBar({ error }: { error: RunError }) {
  return (
    <MessageBar intent="error" layout="multiline">
      <MessageBarBody>
        <div>{t(error.key)}</div>
        {error.correlationId !== undefined && <div>{`${t("run.reference")} ${error.correlationId}`}</div>}
      </MessageBarBody>
    </MessageBar>
  );
}

export type RunBlockProps = {
  run: ThreadRun;
  actions: SuggestionActions;
  doc: Pick<WordDocumentPort, "selectCitation">;
};

/**
 * One run in the thread: the lawyer's message (agent chip, source chips and prompt), a banner when what the run was
 * given looked like it held instructions to an AI, the agent's steps, the questions it asked with their answers, the
 * streamed answer with its citations, and the suggestions card. Each part enters as it arrives.
 */
export function RunBlock({ run, actions, doc }: RunBlockProps) {
  const styles = useStyles();
  const reduced = usePrefersReducedMotion();
  const part = enterVariants(reduced);
  const active = run.status === "starting" || run.status === "streaming";
  const hasAnswer = active || run.answer !== "" || run.citations.length > 0;
  const answered = run.questions.filter((question) => question.status === "answered");
  const injection = run.warnings.find((warning) => warning.code === "injection_suspected");
  return (
    <motion.article
      className={styles.root}
      data-testid="run"
      data-status={run.status}
      variants={staggerVariants(reduced)}
      initial={enterFrom(reduced)}
      animate="visible"
    >
      <motion.div className={styles.message} data-testid="user-message" variants={part}>
        {(run.agent !== undefined || run.sources.length > 0) && (
          <div className={styles.chips}>
            {run.agent !== undefined && <AgentChip name={run.agent.name} />}
            {run.sources.map((source) => (
              <SourceChip key={source.id} title={source.title} fileName={source.fileName} />
            ))}
          </div>
        )}
        <p className={styles.prompt}>{run.prompt}</p>
      </motion.div>
      {injection !== undefined && (
        <motion.div variants={part}>
          <InjectionBanner detail={injection.detail} />
        </motion.div>
      )}
      {run.steps.length > 0 && <StepsList steps={run.steps} />}
      {answered.length > 0 && (
        <motion.ul className={styles.answers} data-testid="answered-questions" variants={part}>
          {answered.map((question) => (
            <li key={question.questionId}>{`${question.prompt} · ${answerText(question)}`}</li>
          ))}
        </motion.ul>
      )}
      {hasAnswer && (
        <motion.div variants={part}>
          <Answer
            answer={run.answer}
            citations={run.citations}
            ordinals={run.ordinals}
            streaming={active}
            doc={doc}
          />
        </motion.div>
      )}
      {run.suggestions.length > 0 && <SuggestionsCard run={run} actions={actions} />}
      {run.status === "cancelled" && (
        <motion.p className={styles.notice} variants={part}>
          {t("run.cancelled")}
        </motion.p>
      )}
      {run.error !== undefined && (
        <motion.div variants={part}>
          <RunErrorBar error={run.error} />
        </motion.div>
      )}
    </motion.article>
  );
}
