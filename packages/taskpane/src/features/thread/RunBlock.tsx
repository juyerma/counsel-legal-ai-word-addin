import { makeStyles, MessageBar, MessageBarBody } from "@fluentui/react-components";
import type { WordDocumentPort } from "@counsel/office-gateway";
import { motion } from "motion/react";
import type { ReactNode } from "react";
import type { SuggestionActions } from "../../thread/suggestionActions";
import type { RunError, ThreadRun } from "../../thread/threadStore";
import { t } from "../../strings/t";
import { enterFrom, enterVariants, staggerVariants } from "../../theme/motion";
import { usePrefersReducedMotion } from "../../theme/reducedMotion";
import { AgentChip } from "../composer/AgentChip";
import { Answer } from "./Answer";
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
  prompt: {
    margin: 0,
    color: "var(--c-ink)",
    fontSize: "13px",
    lineHeight: "20px",
    whiteSpace: "pre-wrap",
    overflowWrap: "anywhere",
  },
  notice: { margin: 0, color: "var(--c-muted)", fontSize: "12px", lineHeight: "16px" },
});

type SuggestionsSlotProps = { run: ThreadRun; actions: SuggestionActions };

/** The suggestions card's place in a run, after the answer. It shows nothing until the card exists. */
const SuggestionsSlot: (props: SuggestionsSlotProps) => ReactNode = () => null;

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
 * One run in the thread: the lawyer's message (agent chip and prompt), the agent's steps, the streamed answer with
 * its citations, and the suggestions card. Each part enters as it arrives.
 */
export function RunBlock({ run, actions, doc }: RunBlockProps) {
  const styles = useStyles();
  const reduced = usePrefersReducedMotion();
  const part = enterVariants(reduced);
  const active = run.status === "starting" || run.status === "streaming";
  const hasAnswer = active || run.answer !== "" || run.citations.length > 0;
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
        {run.agent !== undefined && <AgentChip name={run.agent.name} />}
        <p className={styles.prompt}>{run.prompt}</p>
      </motion.div>
      {run.steps.length > 0 && <StepsList steps={run.steps} />}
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
      <SuggestionsSlot run={run} actions={actions} />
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
