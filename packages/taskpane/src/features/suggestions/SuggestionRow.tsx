import { Button, makeStyles, mergeClasses, Spinner, Tooltip } from "@fluentui/react-components";
import {
  AddSquare16Regular,
  CheckmarkCircle16Filled,
  Delete16Regular,
  Edit16Regular,
  Flag16Regular,
  SubtractSquare16Regular,
  Warning16Regular,
  type FluentIcon,
} from "@fluentui/react-icons";
import type { RiskTag, Suggestion } from "@counsel/shared";
import { motion } from "motion/react";
import { useCallback, useEffect, useRef, useState, type MouseEvent, type ReactNode } from "react";
import type { SuggestionActions } from "../../thread/suggestionActions";
import type { SuggestionItem, SuggestionStatus } from "../../thread/threadStore";
import { hasString, t } from "../../strings/t";
import { COLLAPSE_S, EASE, enterVariants } from "../../theme/motion";
import { usePrefersReducedMotion } from "../../theme/reducedMotion";
import { citationNoticeKey } from "../shared/citationNotice";
import { ParagraphPreview } from "./ParagraphPreview";
import { RedlinePreview } from "./RedlinePreview";

/** How long "Copied" shows after a copy. */
export const COPIED_MS = 2000;

/** Content under the title lines up with it, past the 16 px icon and the gap. */
const INDENT = "24px";

const useStyles = makeStyles({
  row: {
    padding: "12px 12px 12px 14px",
    borderTop: "1px solid var(--c-line)",
    outlineStyle: "none",
    ":focus-visible": { outline: "2px solid var(--c-ink)", outlineOffset: "-2px" },
  },
  compact: { padding: "4px 8px 4px 14px" },
  head: { display: "flex", alignItems: "flex-start", gap: "8px" },
  line: { display: "flex", alignItems: "center", gap: "8px", minHeight: "36px" },
  icon: {
    display: "inline-flex",
    flexShrink: 0,
    alignItems: "center",
    width: "16px",
    height: "20px",
    color: "var(--c-muted)",
  },
  check: { flexShrink: 0, color: "var(--c-ink)" },
  title: {
    flexGrow: 1,
    minWidth: 0,
    color: "var(--c-ink)",
    fontSize: "13px",
    fontWeight: 600,
    lineHeight: "20px",
    overflowWrap: "anywhere",
  },
  // Wraps rather than cuts, so the status at its end always shows.
  lineText: {
    flexGrow: 1,
    minWidth: 0,
    padding: "6px 0",
    color: "var(--c-ink)",
    fontSize: "13px",
    lineHeight: "20px",
    overflowWrap: "anywhere",
  },
  muted: { color: "var(--c-muted)" },
  tags: {
    listStyleType: "none",
    display: "flex",
    flexWrap: "wrap",
    gap: "4px",
    margin: `6px 0 0 ${INDENT}`,
    padding: 0,
  },
  tag: {
    padding: "1px 8px",
    border: "1px solid var(--c-line)",
    borderRadius: "999px",
    color: "var(--c-ink)",
    fontSize: "12px",
    lineHeight: "16px",
  },
  rationale: {
    margin: `6px 0 0 ${INDENT}`,
    color: "var(--c-muted)",
    fontSize: "12px",
    lineHeight: "18px",
    whiteSpace: "pre-wrap",
    overflowWrap: "anywhere",
  },
  preview: {
    display: "block",
    boxSizing: "border-box",
    width: `calc(100% - ${INDENT})`,
    margin: `8px 0 0 ${INDENT}`,
    padding: "8px 10px",
    border: "none",
    borderRadius: "var(--c-radius-btn)",
    backgroundColor: "var(--c-bg)",
    color: "var(--c-ink)",
    fontFamily: "inherit",
    textAlign: "left",
  },
  previewButton: {
    cursor: "pointer",
    ":hover": { backgroundColor: "var(--c-soft)" },
    ":focus-visible": { outline: "2px solid var(--c-ink)", outlineOffset: "2px" },
  },
  quote: { fontSize: "13px", lineHeight: "20px", overflowWrap: "anywhere" },
  message: {
    display: "flex",
    alignItems: "flex-start",
    gap: "6px",
    margin: `8px 0 0 ${INDENT}`,
    color: "var(--c-ink)",
    fontSize: "12px",
    lineHeight: "18px",
  },
  messageIcon: { flexShrink: 0, marginTop: "1px", color: "var(--c-muted)" },
  sub: { margin: `0 0 4px ${INDENT}`, color: "var(--c-muted)", fontSize: "12px", lineHeight: "18px" },
  // Wrapped buttons stay at the right; the first (discard) keeps the left.
  actions: {
    display: "flex",
    flexWrap: "wrap",
    justifyContent: "flex-end",
    alignItems: "center",
    gap: "6px",
    marginTop: "10px",
  },
  leading: { marginRight: "auto" },
  button: { minWidth: "auto" },
  iconButton: { minWidth: "32px", width: "32px", height: "32px" },
  // Stays in the page while empty, so assistive technology hears what appears in it.
  notice: {
    margin: `6px 0 0 ${INDENT}`,
    color: "var(--c-muted)",
    fontSize: "12px",
    lineHeight: "18px",
    ":empty": { margin: 0 },
  },
});

/** `true` for `ms` after each call. */
function useFlash(ms: number): [boolean, () => void] {
  const [on, setOn] = useState(false);
  const timer = useRef<ReturnType<typeof setTimeout>>();
  useEffect(() => () => clearTimeout(timer.current), []);
  const flash = useCallback(() => {
    clearTimeout(timer.current);
    setOn(true);
    timer.current = setTimeout(() => setOn(false), ms);
  }, [ms]);
  return [on, flash];
}

const ONE_LINE: ReadonlySet<SuggestionStatus> = new Set(["discarded", "applied", "rejected"]);

const KIND_ICONS: Record<Suggestion["kind"], FluentIcon> = {
  edit: Edit16Regular,
  flag: Flag16Regular,
  insertParagraph: AddSquare16Regular,
  deleteParagraph: SubtractSquare16Regular,
};

/** The suggestion's risk tags; a paragraph deletion always says that it deletes text. */
const riskTagsOf = ({ kind, riskTags }: Suggestion): RiskTag[] =>
  kind === "deleteParagraph" && !riskTags.includes("deletion") ? [...riskTags, "deletion"] : riskTags;

/** The message for a `failed` or `blocked` item; Word's generic failure when it has none. */
const problemKey = (item: SuggestionItem) =>
  item.messageKey !== undefined && hasString(item.messageKey) ? item.messageKey : "suggestion.failed.office_error";

/**
 * The message for a conflict. A paragraph suggestion's may mean an earlier Apply already landed, so the lawyer is told
 * to look before pasting a second copy.
 */
const conflictKey = ({ kind }: Suggestion) =>
  kind === "insertParagraph" || kind === "deleteParagraph" ? "suggestion.conflictParagraph" : "suggestion.conflict";

type ApplyOptions = { withComment?: boolean; reanchor?: boolean };

export type SuggestionRowProps = {
  runLocalId: string;
  item: SuggestionItem;
  actions: SuggestionActions;
  /** Changes whenever a row of the card changes status: only then do rows animate their layout. */
  layoutKey: string;
};

/**
 * One suggestion in the card, with what it says and the actions open to it in its status. Titles, rationale, quotes
 * and previews are model output: only ever text nodes.
 */
export function SuggestionRow({ runLocalId, item, actions, layoutKey }: SuggestionRowProps) {
  const styles = useStyles();
  const reduced = usePrefersReducedMotion();
  const { suggestion, status } = item;
  const { id, title } = suggestion;
  const row = useRef<HTMLLIElement>(null);
  const discardButton = useRef<HTMLButtonElement>(null);
  const undoButton = useRef<HTMLButtonElement>(null);
  /** Where focus goes once the row shows its next status, because the control the lawyer used is gone. */
  const focusNext = useRef<"undo" | "discard">();
  const [notice, setNotice] = useState<{ key: string; status: SuggestionStatus }>();
  const [copied, flashCopied] = useFlash(COPIED_MS);

  useEffect(() => {
    const target = focusNext.current === "undo" ? undoButton.current : discardButton.current;
    if (focusNext.current === undefined || target === null) return;
    focusNext.current = undefined;
    target.focus();
  }, [status]);

  // Focus only follows when it was on the control used: a mouse click in WebKit doesn't focus buttons.
  const handOff = (event: MouseEvent<HTMLElement>, next: "undo" | "discard") => {
    if (document.activeElement === event.currentTarget) focusNext.current = next;
  };
  const discard = (event: MouseEvent<HTMLElement>) => {
    handOff(event, "undo");
    actions.discard(runLocalId, id);
  };
  const undo = (event: MouseEvent<HTMLElement>) => {
    handOff(event, "discard");
    actions.undoDiscard(runLocalId, id);
  };
  const apply = (event: MouseEvent<HTMLElement>, opts: ApplyOptions) => {
    if (document.activeElement === event.currentTarget) row.current?.focus();
    void actions.apply(runLocalId, [id], opts);
  };
  const show = async () => {
    try {
      const outcome = await actions.show(runLocalId, id);
      // As a citation chip does when its text changed (Word shows the whole paragraph) or can't be found.
      setNotice(outcome === "selected" ? undefined : { key: citationNoticeKey(outcome), status });
    } catch {
      setNotice({ key: "office.generic", status });
    }
  };
  const copy = async () => {
    try {
      await actions.copy(runLocalId, id);
      setNotice(undefined);
      flashCopied();
    } catch {
      setNotice({ key: "suggestion.copyFailed", status });
    }
  };

  const KindIcon = KIND_ICONS[suggestion.kind];
  const icon = (
    <span className={styles.icon} aria-hidden="true">
      <KindIcon />
    </span>
  );
  const riskTags = riskTagsOf(suggestion);
  const preview =
    suggestion.kind === "edit" ? (
      <RedlinePreview baseText={suggestion.baseText} ops={suggestion.ops} />
    ) : suggestion.kind === "flag" ? (
      <q className={styles.quote}>{suggestion.quote}</q>
    ) : (
      <ParagraphPreview suggestion={suggestion} />
    );
  const copyButton = (
    <Button className={styles.button} appearance="secondary" onClick={() => void copy()}>
      {t("suggestion.copy")}
    </Button>
  );
  const message = (text: string) => (
    <p className={styles.message}>
      <Warning16Regular className={styles.messageIcon} aria-hidden="true" />
      {text}
    </p>
  );

  let body: ReactNode;
  switch (status) {
    case "discarded":
      body = (
        <div className={styles.line}>
          {icon}
          <span className={mergeClasses(styles.lineText, styles.muted)}>
            {`${title} · ${t("suggestion.discarded")}`}
          </span>
          <Button ref={undoButton} className={styles.button} appearance="subtle" onClick={undo}>
            {t("suggestion.undo")}
          </Button>
        </div>
      );
      break;
    case "rejected":
      body = (
        <>
          <div className={styles.line}>
            {icon}
            <span className={mergeClasses(styles.lineText, styles.muted)}>
              {`${title} · ${t("suggestion.rejected")}`}
            </span>
          </div>
          {item.messageKey !== undefined && hasString(item.messageKey) && (
            <p className={styles.sub}>{t(item.messageKey)}</p>
          )}
        </>
      );
      break;
    case "applied": {
      const withComment = (item.record?.commentIds.length ?? 0) > 0;
      body = (
        <>
          <div className={styles.line}>
            <CheckmarkCircle16Filled className={styles.check} aria-label={t("suggestion.applied")} />
            <span className={styles.lineText}>
              {withComment ? `${title} · ${t("suggestion.withComment")}` : title}
            </span>
            <Button className={styles.button} appearance="subtle" onClick={() => void show()}>
              {t("suggestion.show")}
            </Button>
          </div>
          {item.verified === false && <p className={styles.sub}>{t("suggestion.unverified")}</p>}
        </>
      );
      break;
    }
    default:
      body = (
        <>
          <div className={styles.head}>
            {icon}
            <span className={styles.title}>{title}</span>
            {status === "applying" && <Spinner size="extra-tiny" aria-label={t("suggestion.applying")} />}
          </div>
          {riskTags.length > 0 && (
            <ul className={styles.tags}>
              {riskTags.map((tag) => (
                <li key={tag} className={styles.tag}>
                  {t(`risk.${tag}`)}
                </li>
              ))}
            </ul>
          )}
          {suggestion.rationale !== undefined && status !== "failed" && status !== "blocked" && (
            <p className={styles.rationale}>{suggestion.rationale}</p>
          )}
          {status === "pending" && (
            <button
              type="button"
              className={mergeClasses(styles.preview, styles.previewButton)}
              title={t("suggestion.showInWord")}
              onClick={() => void show()}
            >
              {preview}
            </button>
          )}
          {(status === "applying" || status === "conflict") && <div className={styles.preview}>{preview}</div>}
          {status === "conflict" && message(t(conflictKey(suggestion)))}
          {(status === "failed" || status === "blocked") && message(t(problemKey(item)))}
          {status === "pending" && (
            <div className={styles.actions}>
              <Tooltip content={t("suggestion.discard")} relationship="label">
                <Button
                  ref={discardButton}
                  className={mergeClasses(styles.iconButton, styles.leading)}
                  appearance="subtle"
                  icon={<Delete16Regular />}
                  onClick={discard}
                />
              </Tooltip>
              {suggestion.kind === "flag" ? (
                <Button className={styles.button} appearance="secondary" onClick={(event) => apply(event, {})}>
                  {t("suggestion.addComment")}
                </Button>
              ) : (
                <>
                  <Button
                    className={styles.button}
                    appearance="subtle"
                    onClick={(event) => apply(event, { withComment: true })}
                  >
                    {t("suggestion.applyWithComment")}
                  </Button>
                  <Button className={styles.button} appearance="secondary" onClick={(event) => apply(event, {})}>
                    {t("suggestion.apply")}
                  </Button>
                </>
              )}
            </div>
          )}
          {status === "conflict" && (
            <div className={styles.actions}>
              <Button className={mergeClasses(styles.button, styles.leading)} appearance="subtle" onClick={discard}>
                {t("suggestion.discard")}
              </Button>
              {copyButton}
              {/* Only an edit moves onto the current text: a flag or a paragraph suggestion would conflict again. */}
              {suggestion.kind === "edit" && (
                <Button
                  className={styles.button}
                  appearance="secondary"
                  onClick={(event) => apply(event, { reanchor: true })}
                >
                  {t("suggestion.applyToCurrent")}
                </Button>
              )}
            </div>
          )}
          {(status === "failed" || status === "blocked") && <div className={styles.actions}>{copyButton}</div>}
        </>
      );
  }

  const collapse = { duration: reduced ? 0 : COLLAPSE_S, ease: EASE };
  return (
    <motion.li
      ref={row}
      className={mergeClasses(styles.row, ONE_LINE.has(status) && styles.compact)}
      data-testid="suggestion"
      data-status={status}
      data-suggestion-id={id}
      tabIndex={-1}
      onFocus={() => actions.focus(runLocalId, id)}
      onClick={() => actions.focus(runLocalId, id)}
      variants={enterVariants(reduced)}
      layout
      layoutDependency={layoutKey}
      transition={{ layout: collapse }}
    >
      <motion.div layout="position" layoutDependency={layoutKey} transition={{ layout: collapse }}>
        {body}
        <p className={styles.notice} aria-live="polite">
          {notice !== undefined && notice.status === status ? t(notice.key) : copied ? t("suggestion.copied") : null}
        </p>
      </motion.div>
    </motion.li>
  );
}
