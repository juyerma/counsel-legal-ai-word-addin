import { Button, makeStyles } from "@fluentui/react-components";
import { motion } from "motion/react";
import { t } from "../../strings/t";
import { enterFrom, enterVariants, staggerVariants } from "../../theme/motion";
import { usePrefersReducedMotion } from "../../theme/reducedMotion";

const useStyles = makeStyles({
  root: {
    display: "flex",
    flexDirection: "column",
    alignItems: "center",
    justifyContent: "center",
    gap: "20px",
    minHeight: "100%",
    padding: "24px 0",
    boxSizing: "border-box",
  },
  mark: {
    fontFamily: "var(--c-serif)",
    fontSize: "44px",
    lineHeight: "48px",
    color: "var(--c-ink)",
    userSelect: "none",
  },
  pills: {
    listStyleType: "none",
    margin: 0,
    padding: 0,
    display: "flex",
    flexDirection: "column",
    alignItems: "center",
    gap: "8px",
  },
  pill: {
    minHeight: "32px",
    padding: "0 14px",
    border: "1px solid var(--c-line)",
    borderRadius: "999px",
    backgroundColor: "var(--c-surface)",
    color: "var(--c-ink)",
    fontSize: "13px",
    fontWeight: 400,
    ":hover": { backgroundColor: "var(--c-soft)", border: "1px solid var(--c-line)", color: "var(--c-ink)" },
    ":hover:active": { backgroundColor: "var(--c-line)", border: "1px solid var(--c-line)", color: "var(--c-ink)" },
  },
});

/** The prompts a new thread offers, as string keys. */
const PROMPTS = ["empty.summarize", "empty.findIssues", "empty.playbook"] as const;

export type EmptyStateProps = {
  /** A pill was picked; its prompt goes into the composer. */
  onPick: (prompt: string) => void;
};

/** A thread before its first run: the "C" mark and three prompt pills. */
export function EmptyState({ onPick }: EmptyStateProps) {
  const styles = useStyles();
  const reduced = usePrefersReducedMotion();
  const item = enterVariants(reduced);
  return (
    <motion.div
      className={styles.root}
      variants={staggerVariants(reduced)}
      initial={enterFrom(reduced)}
      animate="visible"
    >
      <motion.span className={styles.mark} aria-hidden="true" variants={item}>
        C
      </motion.span>
      <motion.ul className={styles.pills} aria-label={t("empty.prompts")} variants={staggerVariants(reduced)}>
        {PROMPTS.map((key) => (
          <motion.li key={key} variants={item}>
            <Button className={styles.pill} shape="circular" onClick={() => onPick(t(key))}>
              {t(key)}
            </Button>
          </motion.li>
        ))}
      </motion.ul>
    </motion.div>
  );
}
