import { makeStyles, Spinner, Text, tokens } from "@fluentui/react-components";
import { CheckmarkCircle16Filled, ErrorCircle16Filled } from "@fluentui/react-icons";
import type { RunStep } from "../../thread/threadStore";
import { t } from "../../strings/t";

const useStyles = makeStyles({
  list: {
    listStyleType: "none",
    margin: 0,
    padding: 0,
    display: "flex",
    flexDirection: "column",
    gap: tokens.spacingVerticalXS,
  },
  item: { display: "flex", alignItems: "center", gap: tokens.spacingHorizontalS },
  done: { color: tokens.colorPaletteGreenForeground1, flexShrink: 0 },
  failed: { color: tokens.colorPaletteRedForeground1, flexShrink: 0 },
});

/** The status icon carries its own label, so a step never relies on color alone. */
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

export function StepsTimeline({ steps }: { steps: readonly RunStep[] }) {
  const styles = useStyles();
  if (steps.length === 0) return null;
  return (
    <ul className={styles.list} aria-label={t("ask.steps")} data-testid="steps">
      {steps.map((step) => (
        <li key={step.stepId} className={styles.item} data-status={step.status}>
          <StepIcon status={step.status} />
          <Text size={200}>{step.label}</Text>
        </li>
      ))}
    </ul>
  );
}
