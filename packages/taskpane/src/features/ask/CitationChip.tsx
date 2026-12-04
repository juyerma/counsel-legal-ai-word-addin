import { Button, Caption1, makeStyles, tokens } from "@fluentui/react-components";
import type { WordDocumentPort } from "@counsel/office-gateway";
import { useId, useState } from "react";
import type { RunCitation } from "../../run/runStore";
import { t } from "../../strings/t";

const useStyles = makeStyles({
  root: { display: "inline-flex", alignItems: "center", gap: tokens.spacingHorizontalXS },
  notice: { color: tokens.colorNeutralForeground3 },
});

export type CitationChipProps = {
  citation: RunCitation;
  /** The paragraph's ordinal when it was served to the model; the chip shows the pid without it. */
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
      setNoticeKey(outcome === "selected" ? undefined : "citation.changed");
    } catch {
      setNoticeKey("office.generic");
    }
  };

  return (
    <span className={styles.root}>
      <Button
        size="small"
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
