import { makeStyles } from "@fluentui/react-components";
import type { WordDocumentPort } from "@counsel/office-gateway";
import { motion } from "motion/react";
import type { RunCitation } from "../../thread/threadStore";
import { t } from "../../strings/t";
import { enterVariants, staggerVariants } from "../../theme/motion";
import { usePrefersReducedMotion } from "../../theme/reducedMotion";
import { CitationChip } from "./CitationChip";

const useStyles = makeStyles({
  root: { display: "flex", flexDirection: "column", gap: "10px" },
  text: {
    margin: 0,
    color: "var(--c-ink)",
    fontSize: "13px",
    lineHeight: "20px",
    whiteSpace: "pre-wrap",
    overflowWrap: "anywhere",
  },
  // A blinking block caret, by opacity only; steady with reduced motion.
  caret: {
    display: "inline-block",
    width: "7px",
    height: "15px",
    marginLeft: "2px",
    verticalAlign: "-2px",
    backgroundColor: "var(--c-ink)",
    animationName: { "0%": { opacity: 1 }, "50%": { opacity: 0 }, "100%": { opacity: 1 } },
    animationDuration: "1s",
    animationTimingFunction: "steps(1, end)",
    animationIterationCount: "infinite",
    "@media (prefers-reduced-motion: reduce)": { animationName: "none" },
  },
  chips: {
    listStyleType: "none",
    margin: 0,
    padding: 0,
    display: "flex",
    flexWrap: "wrap",
    gap: "6px",
  },
});

export type AnswerProps = {
  answer: string;
  citations: readonly RunCitation[];
  /** pid → ordinal in the run's snapshot. */
  ordinals: Readonly<Record<string, number>>;
  /** Shows the caret after the text. */
  streaming: boolean;
  doc: Pick<WordDocumentPort, "selectCitation">;
};

/** The answer is model output: it is only ever rendered as a text node, never as HTML or markdown. */
export function Answer({ answer, citations, ordinals, streaming, doc }: AnswerProps) {
  const styles = useStyles();
  const reduced = usePrefersReducedMotion();
  const chip = enterVariants(reduced);
  return (
    <section className={styles.root} aria-label={t("ask.answer")} aria-busy={streaming}>
      <p className={styles.text}>
        <span data-testid="answer">{answer}</span>
        {streaming && <span className={styles.caret} data-testid="caret" aria-hidden="true" />}
      </p>
      {citations.length > 0 && (
        <motion.ul className={styles.chips} aria-label={t("ask.citations")} variants={staggerVariants(reduced)}>
          {citations.map((c) => (
            <motion.li key={c.citationId} variants={chip}>
              <CitationChip
                citation={c}
                ordinal={Object.hasOwn(ordinals, c.pid) ? ordinals[c.pid] : undefined}
                doc={doc}
              />
            </motion.li>
          ))}
        </motion.ul>
      )}
    </section>
  );
}
