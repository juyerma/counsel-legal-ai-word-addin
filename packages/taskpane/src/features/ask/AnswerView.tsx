import { makeStyles, Text, tokens } from "@fluentui/react-components";
import type { WordDocumentPort } from "@counsel/office-gateway";
import type { RunCitation } from "../../thread/threadStore";
import { t } from "../../strings/t";
import { CitationChip } from "./CitationChip";

const useStyles = makeStyles({
  root: { display: "flex", flexDirection: "column", gap: tokens.spacingVerticalS },
  text: { whiteSpace: "pre-wrap", overflowWrap: "anywhere" },
  chips: {
    listStyleType: "none",
    margin: 0,
    padding: 0,
    display: "flex",
    flexWrap: "wrap",
    gap: tokens.spacingHorizontalXS,
  },
});

export type AnswerViewProps = {
  answer: string;
  citations: readonly RunCitation[];
  /** pid → ordinal in the run's snapshot. */
  ordinals: Readonly<Record<string, number>>;
  streaming: boolean;
  doc: Pick<WordDocumentPort, "selectCitation">;
};

/** The answer is model output: it is only ever rendered as a text node, never as HTML or markdown. */
export function AnswerView({ answer, citations, ordinals, streaming, doc }: AnswerViewProps) {
  const styles = useStyles();
  return (
    <section className={styles.root} aria-label={t("ask.answer")} aria-busy={streaming}>
      <Text className={styles.text} data-testid="answer">
        {answer}
      </Text>
      {citations.length > 0 && (
        <ul className={styles.chips} aria-label={t("ask.citations")}>
          {citations.map((c) => (
            <li key={c.citationId}>
              <CitationChip
                citation={c}
                ordinal={Object.hasOwn(ordinals, c.pid) ? ordinals[c.pid] : undefined}
                doc={doc}
              />
            </li>
          ))}
        </ul>
      )}
    </section>
  );
}
