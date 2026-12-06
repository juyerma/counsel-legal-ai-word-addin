import { makeStyles, mergeClasses, ToggleButton } from "@fluentui/react-components";
import { Add16Regular, Checkmark16Regular, Document20Regular } from "@fluentui/react-icons";
import type { LibraryDocSummary, LibraryDocumentType, LibrarySearchResult, Matter } from "@counsel/shared";
import { useId, useRef, type MouseEvent } from "react";
import { MAX_SOURCES } from "../../composer/composerStore";
import { t, type StringKey } from "../../strings/t";
import { DisabledReason } from "../shared/DisabledReason";
import { Snippet } from "./Snippet";

const useStyles = makeStyles({
  // The file name shares its line with Add; the meta and snippet run under both.
  row: {
    display: "grid",
    gridTemplateColumns: "32px minmax(0, 1fr) auto",
    columnGap: "10px",
    rowGap: "2px",
    alignItems: "start",
    padding: "8px",
    borderRadius: "var(--c-radius-btn)",
    cursor: "pointer",
    ":hover": { backgroundColor: "var(--c-soft)" },
    ":focus-within": { backgroundColor: "var(--c-soft)" },
  },
  tile: {
    gridRow: 1,
    display: "inline-flex",
    alignItems: "center",
    justifyContent: "center",
    width: "32px",
    height: "32px",
    borderRadius: "var(--c-radius-btn)",
    backgroundColor: "var(--c-src)",
    color: "var(--c-ink)",
  },
  name: {
    gridColumn: 2,
    gridRow: 1,
    alignSelf: "center",
    justifySelf: "start",
    maxWidth: "100%",
    margin: 0,
    padding: 0,
    border: "none",
    borderRadius: "4px",
    backgroundColor: "transparent",
    color: "var(--c-ink)",
    fontFamily: "inherit",
    fontSize: "13px",
    fontWeight: 600,
    lineHeight: "20px",
    textAlign: "start",
    overflowWrap: "anywhere",
    cursor: "pointer",
    ":focus-visible": { outline: "2px solid var(--c-ink)", outlineOffset: "2px" },
  },
  meta: {
    gridColumn: "2 / 4",
    color: "var(--c-muted)",
    fontSize: "12px",
    lineHeight: "16px",
    overflowWrap: "anywhere",
  },
  // At most three lines: the snippet starts just before its first match, so the bolded words show.
  snippet: {
    gridColumn: "2 / 4",
    display: "-webkit-box",
    WebkitBoxOrient: "vertical",
    WebkitLineClamp: 3,
    overflow: "hidden",
    color: "var(--c-muted)",
    fontSize: "12px",
    lineHeight: "16px",
    overflowWrap: "anywhere",
  },
  action: { gridColumn: 3, gridRow: 1 },
  add: {
    minWidth: 0,
    height: "32px",
    padding: "0 10px",
    border: "1px solid var(--c-line)",
    borderRadius: "var(--c-radius-btn)",
    backgroundColor: "var(--c-surface)",
    color: "var(--c-ink)",
    fontSize: "12px",
    fontWeight: 600,
    ":hover": { border: "1px solid var(--c-line)", backgroundColor: "var(--c-soft)", color: "var(--c-ink)" },
    ":hover:active": { border: "1px solid var(--c-line)", backgroundColor: "var(--c-line)", color: "var(--c-ink)" },
  },
  // Not by colour alone: Added has a check and is pressed.
  added: {
    border: "1px solid var(--c-line)",
    backgroundColor: "var(--c-soft)",
    color: "var(--c-ink)",
    ":hover": { border: "1px solid var(--c-line)", backgroundColor: "var(--c-line)", color: "var(--c-ink)" },
    ":hover:active": { border: "1px solid var(--c-line)", backgroundColor: "var(--c-line)", color: "var(--c-ink)" },
  },
  // Not by colour alone: Add that can't add is also dashed, and says why.
  blocked: {
    border: "1px dashed var(--c-line)",
    backgroundColor: "transparent",
    color: "var(--c-muted)",
    cursor: "not-allowed",
    ":hover": { border: "1px dashed var(--c-line)", backgroundColor: "transparent", color: "var(--c-muted)" },
    ":hover:active": { border: "1px dashed var(--c-line)", backgroundColor: "transparent", color: "var(--c-muted)" },
  },
});

const TYPE_LABELS: Record<LibraryDocumentType, StringKey> = {
  precedent: "library.type.precedent",
  playbook: "library.type.playbook",
  clauseBank: "library.type.clauseBank",
  termSheet: "library.type.termSheet",
  other: "library.type.other",
};

/** Between the parts of a document's meta line. */
export const META_SEPARATOR = " · ";

/** The document's type, as the lawyer reads it. */
export const typeLabel = (type: LibraryDocumentType): string => t(TYPE_LABELS[type]);

/** The name of the document's matter: "Firm" for a firm-wide document; its id until the matters load. */
export function matterLabel(matter: string | undefined, matters: readonly Matter[] | undefined): string {
  if (matter === undefined) return t("library.firm");
  return matters?.find((candidate) => candidate.id === matter)?.name ?? matter;
}

export type AddButtonProps = {
  fileName: string;
  /** The document is attached to the composer. */
  attached: boolean;
  /** `MAX_SOURCES` documents are attached. */
  full: boolean;
  /** Attaches the document, or removes it once attached. */
  onToggle: () => void;
};

/**
 * Add, named for the document: attaches it to the composer. Once attached it reads Added, with a check, and is
 * pressed; pressing it removes the document. While `MAX_SOURCES` are attached, Add is disabled, with the reason.
 */
export function AddButton({ fileName, attached, full, onToggle }: AddButtonProps) {
  const styles = useStyles();
  const blocked = full && !attached;
  return (
    <DisabledReason disabled={blocked} reason={t("composer.sourcesFull", { max: MAX_SOURCES })}>
      <ToggleButton
        className={mergeClasses(styles.add, attached && styles.added, blocked && styles.blocked)}
        checked={attached}
        icon={attached ? <Checkmark16Regular /> : <Add16Regular />}
        aria-label={t("library.addNamed", { fileName })}
        disabledFocusable={blocked}
        onClick={onToggle}
      >
        {t(attached ? "library.added" : "library.add")}
      </ToggleButton>
    </DisabledReason>
  );
}

export type LibraryResultProps = {
  result: LibrarySearchResult;
  /** The Library's matters, for the matter's name. */
  matters: readonly Matter[] | undefined;
  attached: boolean;
  full: boolean;
  /** Opens the document's preview; `from` is the result's file name button, for focus to return to. */
  onOpen: (result: LibrarySearchResult, from: HTMLElement | null) => void;
  onToggle: (doc: LibraryDocSummary) => void;
};

/**
 * A search result: the file name with Add beside it, then the matter and type, and the snippet with the matched words
 * bolded.
 * A click anywhere on it but Add opens the preview; from the keyboard, the file name is the button that does it.
 */
export function LibraryResult({ result, matters, attached, full, onOpen, onToggle }: LibraryResultProps) {
  const styles = useStyles();
  const metaId = useId();
  const snippetId = useId();
  const nameButton = useRef<HTMLButtonElement>(null);
  const action = useRef<HTMLDivElement>(null);
  const open = (event: MouseEvent) => {
    if (event.target instanceof Node && action.current?.contains(event.target)) return;
    onOpen(result, nameButton.current);
  };
  return (
    <li className={styles.row} onClick={open}>
      <span className={styles.tile} aria-hidden="true">
        <Document20Regular />
      </span>
      <button ref={nameButton} type="button" className={styles.name} aria-describedby={`${metaId} ${snippetId}`}>
        {result.fileName}
      </button>
      <div ref={action} className={styles.action}>
        <AddButton fileName={result.fileName} attached={attached} full={full} onToggle={() => onToggle(result)} />
      </div>
      <span id={metaId} className={styles.meta}>
        {[matterLabel(result.matter, matters), typeLabel(result.type)].join(META_SEPARATOR)}
      </span>
      <Snippet id={snippetId} className={styles.snippet} snippet={result.snippet} />
    </li>
  );
}
