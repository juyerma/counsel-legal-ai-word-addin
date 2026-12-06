import {
  Button,
  makeStyles,
  MessageBar,
  MessageBarActions,
  MessageBarBody,
  Spinner,
  tokens,
  Tooltip,
} from "@fluentui/react-components";
import { ArrowLeft20Regular } from "@fluentui/react-icons";
import type { LibraryDocSummary, Matter } from "@counsel/shared";
import { useEffect, useId, useRef, useState } from "react";
import type { ApiClient } from "../../api/apiClient";
import { t } from "../../strings/t";
import { AddButton, META_SEPARATOR, matterLabel, typeLabel } from "./LibraryResult";

const useStyles = makeStyles({
  // The page scrolls edge to edge under its bar, which stays.
  root: {
    display: "flex",
    flexDirection: "column",
    flexGrow: 1,
    minHeight: 0,
    margin: "0 -12px",
    padding: "0 12px 12px",
    overflowY: "auto",
  },
  bar: {
    position: "sticky",
    top: 0,
    zIndex: 1,
    display: "flex",
    alignItems: "center",
    justifyContent: "space-between",
    margin: "0 -12px",
    padding: "0 6px 4px",
    backgroundColor: "var(--c-bg)",
  },
  back: { minWidth: "32px", width: "32px", height: "32px" },
  title: {
    margin: "4px 0 0",
    fontFamily: "var(--c-serif)",
    fontSize: "22px",
    fontWeight: tokens.fontWeightRegular,
    lineHeight: "28px",
    color: "var(--c-ink)",
    overflowWrap: "anywhere",
    // Focus lands here when the page opens, for screen readers; it isn't a control.
    outlineStyle: "none",
  },
  meta: { margin: "2px 0 0", color: "var(--c-muted)", fontSize: "12px", lineHeight: "16px", overflowWrap: "anywhere" },
  status: { alignSelf: "flex-start", margin: "16px 0 0" },
  notice: { margin: "16px 0 0" },
  text: {
    display: "flex",
    flexDirection: "column",
    gap: "10px",
    margin: "16px 0 0",
    color: "var(--c-ink)",
    fontSize: "13px",
    lineHeight: "20px",
    overflowWrap: "anywhere",
  },
  paragraph: { margin: 0 },
});

const dateFormat = new Intl.DateTimeFormat("en", { dateStyle: "medium", timeZone: "UTC" });

/** A `YYYY-MM-DD` date as the lawyer reads it ("Nov 20, 2026"), whatever the time zone. */
const formatDate = (date: string) => dateFormat.format(new Date(`${date}T00:00:00Z`));

/** The document's text, a paragraph per block between blank lines. */
const paragraphsOf = (text: string) =>
  text
    .split(/\n\s*\n/)
    .map((paragraph) => paragraph.trim())
    .filter((paragraph) => paragraph !== "");

type TextState = { text?: string; loading: boolean; failed: boolean };

export type LibraryPreviewProps = {
  api: Pick<ApiClient, "getLibraryDoc">;
  /** The document opened: what the result says shows at once, while its text loads. */
  doc: LibraryDocSummary;
  /** The Library's matters, for the matter's name. */
  matters: readonly Matter[] | undefined;
  attached: boolean;
  full: boolean;
  onToggle: () => void;
  onBack: () => void;
};

/**
 * A Library document, read-only: Back and Add in a bar that stays, the title, "file name · matter · type · date", and
 * the text as plain paragraphs. Focus moves to the title when the page opens.
 */
export function LibraryPreview({ api, doc, matters, attached, full, onToggle, onBack }: LibraryPreviewProps) {
  const styles = useStyles();
  const titleId = useId();
  const title = useRef<HTMLHeadingElement>(null);
  const retryButton = useRef<HTMLButtonElement>(null);
  const [attempt, setAttempt] = useState(0);
  const [state, setState] = useState<TextState>({ loading: true, failed: false });
  useEffect(() => {
    title.current?.focus();
  }, []);

  // Only the latest load counts.
  const loads = useRef(0);
  useEffect(() => {
    const load = ++loads.current;
    setState((current) => (current.loading ? current : { ...current, loading: true }));
    void api.getLibraryDoc(doc.id).then(
      ({ text }) => {
        if (load !== loads.current) return;
        // Retry goes away with the notice: focus moves on to the title rather than falling to the page.
        if (retryButton.current !== null && document.activeElement === retryButton.current) title.current?.focus();
        setState({ text, loading: false, failed: false });
      },
      () => {
        if (load === loads.current) setState({ loading: false, failed: true });
      },
    );
  }, [api, doc.id, attempt]);

  const meta = [
    doc.fileName,
    matterLabel(doc.matter, matters),
    typeLabel(doc.type),
    ...(doc.date === undefined ? [] : [formatDate(doc.date)]),
  ];

  return (
    <section className={styles.root} aria-labelledby={titleId}>
      <div className={styles.bar}>
        <Tooltip content={t("library.back")} relationship="label">
          <Button className={styles.back} appearance="subtle" icon={<ArrowLeft20Regular />} onClick={onBack} />
        </Tooltip>
        <AddButton fileName={doc.fileName} attached={attached} full={full} onToggle={onToggle} />
      </div>
      <h2 ref={title} id={titleId} className={styles.title} tabIndex={-1}>
        {doc.title}
      </h2>
      <p className={styles.meta}>{meta.join(META_SEPARATOR)}</p>
      {state.loading && <Spinner className={styles.status} size="tiny" label={t("library.opening")} />}
      {state.failed && (
        <MessageBar className={styles.notice} intent="error" layout="multiline">
          <MessageBarBody>{t("library.openFailed")}</MessageBarBody>
          <MessageBarActions>
            <Button
              ref={retryButton}
              disabledFocusable={state.loading}
              onClick={() => setAttempt((n) => n + 1)}
            >
              {t("boot.retry")}
            </Button>
          </MessageBarActions>
        </MessageBar>
      )}
      {state.text !== undefined && (
        <div className={styles.text}>
          {paragraphsOf(state.text).map((paragraph, index) => (
            <p key={index} className={styles.paragraph}>
              {paragraph}
            </p>
          ))}
        </div>
      )}
    </section>
  );
}
