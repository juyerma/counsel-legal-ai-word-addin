import { Button, Caption1, makeStyles } from "@fluentui/react-components";
import type { WordDocumentPort } from "@counsel/office-gateway";
import { useId, useState } from "react";
import type { RunCitation } from "../../thread/threadStore";
import { t } from "../../strings/t";
import { citationNoticeKey } from "../shared/citationNotice";

const useStyles = makeStyles({
  root: { display: "inline-flex", alignItems: "center", gap: "6px" },
  // A source chip: ink on the source colour, fully rounded; 32 px tall to be easy to hit.
  chip: {
    minWidth: "auto",
    minHeight: "32px",
    padding: "0 12px",
    border: "none",
    borderRadius: "999px",
    backgroundColor: "var(--c-src)",
    color: "var(--c-ink)",
    fontSize: "12px",
    fontWeight: 600,
    ":hover": { backgroundColor: "var(--c-line)", color: "var(--c-ink)" },
    ":hover:active": { backgroundColor: "var(--c-line)", color: "var(--c-ink)" },
  },
  notice: { color: "var(--c-muted)" },
});

export type CitationChipProps = {
  citation: RunCitation;
  /** The paragraph's ordinal in the run's snapshot; the chip shows the pid without it. */
  ordinal?: number;
  doc: Pick<WordDocumentPort, "selectCitation">;
};

export function CitationChip({ citation, ordinal, doc }: CitationChipProps) {
  const styles = useStyles();
  const noticeId = useId();
  const [noticeKey, setNoticeKey] = useState<string>();

  const select = async () => {
    try {
      const outcome = await doc.selectCitation(citation.pid, citation.quote);
      setNoticeKey(outcome === "selected" ? undefined : citationNoticeKey(outcome));
    } catch {
      setNoticeKey("office.generic");
    }
  };

  return (
    <span className={styles.root}>
      <Button
        className={styles.chip}
        shape="circular"
        data-pid={citation.pid}
        title={citation.quote}
        aria-describedby={noticeKey === undefined ? undefined : noticeId}
        onClick={() => void select()}
      >
        {`¶ ${ordinal === undefined ? citation.pid : ordinal + 1}`}
      </Button>
      {noticeKey !== undefined && (
        <Caption1 id={noticeId} className={styles.notice}>
          {t(noticeKey)}
        </Caption1>
      )}
    </span>
  );
}
