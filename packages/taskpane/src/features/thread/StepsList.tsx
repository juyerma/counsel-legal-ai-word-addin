import { makeStyles, mergeClasses, Spinner } from "@fluentui/react-components";
import { CheckmarkCircle16Filled, ErrorCircle16Filled } from "@fluentui/react-icons";
import { motion } from "motion/react";
import type { RunStep } from "../../thread/threadStore";
import { t } from "../../strings/t";
import { EASE, enterVariants, staggerVariants } from "../../theme/motion";
import { usePrefersReducedMotion } from "../../theme/reducedMotion";

const REDUCED = "@media (prefers-reduced-motion: reduce)";

const useStyles = makeStyles({
  list: {
    listStyleType: "none",
    margin: 0,
    padding: 0,
    display: "flex",
    flexDirection: "column",
    gap: "6px",
  },
  item: { display: "flex", alignItems: "center", gap: "8px", minHeight: "20px" },
  icon: { display: "inline-flex", flexShrink: 0, width: "16px", height: "16px", alignItems: "center" },
  done: { color: "var(--c-muted)" },
  failed: { color: "var(--c-del)" },
  label: { color: "var(--c-muted)", fontSize: "12px", lineHeight: "16px" },
  // A highlight sweeping across the label, by transform only.
  shimmer: {
    position: "relative",
    display: "inline-block",
    overflow: "hidden",
    color: "var(--c-ink)",
    "::after": {
      content: '""',
      position: "absolute",
      top: 0,
      bottom: 0,
      left: 0,
      width: "100%",
      backgroundImage: "linear-gradient(90deg, transparent 0%, var(--c-bg) 50%, transparent 100%)",
      opacity: 0.75,
      transform: "translateX(-100%)",
      animationName: { from: { transform: "translateX(-100%)" }, to: { transform: "translateX(100%)" } },
      animationDuration: "1.6s",
      animationTimingFunction: "ease-in-out",
      animationIterationCount: "infinite",
    },
    [REDUCED]: { "::after": { animationName: "none", display: "none" } },
  },
});

/** The status icon carries its own label, so a step never relies on colour alone. */
function StepIcon({ status }: { status: RunStep["status"] }) {
  const styles = useStyles();
  const label = t(`ask.step.${status}`);
  switch (status) {
    case "started":
      return <Spinner size="extra-tiny" aria-label={label} />;
    case "done":
      return <CheckmarkCircle16Filled className={styles.done} aria-label={label} />;
    case "failed":
      return <ErrorCircle16Filled className={styles.failed} aria-label={label} />;
  }
}

/** What the agent did, as it happens: a spinner and a shimmering label while a step runs, then a check. */
export function StepsList({ steps }: { steps: readonly RunStep[] }) {
  const styles = useStyles();
  const reduced = usePrefersReducedMotion();
  const item = enterVariants(reduced);
  return (
    <motion.ul
      className={styles.list}
      aria-label={t("ask.steps")}
      data-testid="steps"
      variants={staggerVariants(reduced)}
    >
      {steps.map((step) => (
        <motion.li key={step.stepId} className={styles.item} data-status={step.status} variants={item}>
          {/* Keyed by status, so a finished step fades its check in. */}
          <motion.span
            key={step.status}
            className={styles.icon}
            initial={reduced ? false : { opacity: 0 }}
            animate={{ opacity: 1 }}
            transition={{ duration: 0.2, ease: EASE }}
          >
            <StepIcon status={step.status} />
          </motion.span>
          <span className={mergeClasses(styles.label, step.status === "started" && styles.shimmer)}>{step.label}</span>
        </motion.li>
      ))}
    </motion.ul>
  );
}
