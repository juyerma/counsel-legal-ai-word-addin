import { makeStyles, mergeClasses } from "@fluentui/react-components";
import { Checkmark16Regular } from "@fluentui/react-icons";
import type { AgentInfo, LibrarySearchResult } from "@counsel/shared";
import { motion } from "motion/react";
import { useLayoutEffect, useRef } from "react";
import { MAX_SOURCES } from "../../composer/composerStore";
import { t } from "../../strings/t";
import { enterFrom, enterVariants } from "../../theme/motion";
import { usePrefersReducedMotion } from "../../theme/reducedMotion";

const useStyles = makeStyles({
  root: {
    position: "absolute",
    left: 0,
    right: 0,
    bottom: "calc(100% + 6px)",
    zIndex: 1,
    maxHeight: "300px",
    overflowY: "auto",
    padding: "6px",
    boxSizing: "border-box",
    border: "1px solid var(--c-line)",
    borderRadius: "var(--c-radius-card)",
    backgroundColor: "var(--c-surface)",
    boxShadow: "0 8px 24px rgba(0, 0, 0, 0.08)",
  },
  group: {
    listStyleType: "none",
    margin: 0,
    padding: 0,
    ":not(:first-child)": { marginTop: "6px", paddingTop: "6px", borderTop: "1px solid var(--c-line)" },
  },
  heading: {
    padding: "4px 8px 6px",
    color: "var(--c-muted)",
    fontSize: "11px",
    fontWeight: 600,
    letterSpacing: "0.04em",
    textTransform: "uppercase",
  },
  reason: { padding: "0 8px 6px", color: "var(--c-muted)", fontSize: "12px", lineHeight: "16px" },
  option: {
    display: "flex",
    alignItems: "center",
    gap: "8px",
    minHeight: "40px",
    padding: "6px 8px",
    borderRadius: "var(--c-radius-btn)",
    cursor: "pointer",
  },
  disabled: { cursor: "default" },
  // Not by colour alone: the active option is also outlined in ink (an outline survives forced colours).
  active: { backgroundColor: "var(--c-soft)", outline: "2px solid var(--c-ink)", outlineOffset: "-2px" },
  text: { display: "flex", flexDirection: "column", gap: "2px", flexGrow: 1, minWidth: 0 },
  agentName: { color: "var(--c-chip-ink)", fontSize: "13px", fontWeight: 600, lineHeight: "18px" },
  fileName: { color: "var(--c-ink)", fontSize: "13px", fontWeight: 600, lineHeight: "18px", overflowWrap: "anywhere" },
  // Muted, not faded: a disabled document's name keeps its contrast; aria-disabled and the reason say it's disabled.
  fileNameDisabled: { color: "var(--c-muted)" },
  detail: { color: "var(--c-muted)", fontSize: "12px", lineHeight: "16px", overflowWrap: "anywhere" },
  check: { flexShrink: 0, color: "var(--c-ink)" },
});

/**
 * One choice in the picker: an agent, or a Library document. A document already attached is `attached` (shown
 * checked); `disabled` documents (attached, or `MAX_SOURCES` are) can't be picked.
 */
export type PickerOption =
  | { kind: "agent"; agent: AgentInfo }
  | { kind: "document"; doc: LibrarySearchResult; attached: boolean; disabled: boolean };

/** The DOM id of `option`'s element in the picker `menuId`, for `aria-activedescendant`. */
export const pickerOptionId = (menuId: string, option: PickerOption) =>
  option.kind === "agent" ? `${menuId}-agent-${option.agent.id}` : `${menuId}-document-${option.doc.id}`;

export type PickerMenuProps = {
  id: string;
  /** Never empty: the composer closes the picker when nothing matches. The agents come first, then the documents. */
  options: readonly PickerOption[];
  activeIndex: number;
  /** `MAX_SOURCES` documents are attached: the documents say why they're disabled. */
  full: boolean;
  /** Called for any option pressed, disabled ones too. */
  onPick: (option: PickerOption) => void;
  onActivate: (index: number) => void;
};

/**
 * The `@` and `+` picker above the composer, while the textbox has focus: one listbox with a group of agents and a group
 * of documents. Focus stays in the textbox, which moves the active option with ↑↓ (keeping it in view) and picks it with
 * Enter; pressing an option picks it too, and pressing anywhere else in the picker leaves it open.
 */
export function PickerMenu({ id, options, activeIndex, full, onPick, onActivate }: PickerMenuProps) {
  const styles = useStyles();
  const reduced = usePrefersReducedMotion();
  const root = useRef<HTMLDivElement>(null);
  const agentsHeading = `${id}-agents`;
  const documentsHeading = `${id}-documents`;
  const reasonId = `${id}-full`;
  const activeOption = options[activeIndex];
  const activeId = activeOption === undefined ? undefined : pickerOptionId(id, activeOption);

  // The picker scrolls once it holds more than fits; the active option scrolls into view.
  useLayoutEffect(() => {
    const box = root.current;
    const active = activeId === undefined ? null : document.getElementById(activeId);
    if (box === null || active === null) return;
    // The box is the options' offset parent (it is positioned).
    const top = active.offsetTop;
    const bottom = top + active.offsetHeight;
    if (top < box.scrollTop) box.scrollTop = top;
    else if (bottom > box.scrollTop + box.clientHeight) box.scrollTop = bottom - box.clientHeight;
  }, [activeId]);

  const renderOption = (option: PickerOption, index: number) => {
    const optionId = pickerOptionId(id, option);
    const isActive = index === activeIndex;
    const disabled = option.kind === "document" && option.disabled;
    const labelId = `${optionId}-label`;
    const detailId = `${optionId}-detail`;
    return (
      <li
        key={optionId}
        id={optionId}
        role="option"
        aria-selected={isActive}
        aria-checked={option.kind === "document" ? option.attached : undefined}
        aria-disabled={disabled ? true : undefined}
        aria-labelledby={labelId}
        aria-describedby={disabled && full ? `${detailId} ${reasonId}` : detailId}
        className={mergeClasses(styles.option, disabled && styles.disabled, isActive && styles.active)}
        // Picks on press and keeps focus (and the caret) in the textbox, which would otherwise blur and close the
        // picker before the click. Assistive technology may send only a click, which picks too.
        onMouseDown={(event) => {
          event.preventDefault();
          if (event.button === 0) onPick(option);
        }}
        onMouseEnter={() => onActivate(index)}
        onClick={() => onPick(option)}
      >
        <span className={styles.text}>
          {option.kind === "agent" ? (
            <>
              <span id={labelId} className={styles.agentName}>
                {option.agent.name}
              </span>
              <span id={detailId} className={styles.detail}>
                {option.agent.description}
              </span>
            </>
          ) : (
            <>
              <span id={labelId} className={mergeClasses(styles.fileName, disabled && styles.fileNameDisabled)}>
                {option.doc.fileName}
              </span>
              <span id={detailId} className={styles.detail}>
                {option.doc.title}
              </span>
            </>
          )}
        </span>
        {option.kind === "document" && option.attached && (
          <Checkmark16Regular className={styles.check} aria-hidden="true" />
        )}
      </li>
    );
  };

  const indexed = options.map((option, index) => ({ option, index }));
  const agents = indexed.filter(({ option }) => option.kind === "agent");
  const documents = indexed.filter(({ option }) => option.kind === "document");
  return (
    <motion.div
      ref={root}
      className={styles.root}
      variants={enterVariants(reduced)}
      initial={enterFrom(reduced)}
      animate="visible"
      // A press anywhere in the picker (a heading, the padding, the scrollbar) keeps focus in the textbox, which
      // would otherwise blur and close the picker.
      onMouseDown={(event) => event.preventDefault()}
    >
      <div id={id} role="listbox" aria-label={t("composer.picker")}>
        {agents.length > 0 && (
          <ul role="group" aria-labelledby={agentsHeading} className={styles.group}>
            <li role="presentation" id={agentsHeading} className={styles.heading}>
              {t("composer.agents")}
            </li>
            {agents.map(({ option, index }) => renderOption(option, index))}
          </ul>
        )}
        {documents.length > 0 && (
          <ul role="group" aria-labelledby={documentsHeading} className={styles.group}>
            <li role="presentation" id={documentsHeading} className={styles.heading}>
              {t("composer.documents")}
            </li>
            {full && (
              <li role="presentation" id={reasonId} className={styles.reason}>
                {t("composer.sourcesFull", { max: MAX_SOURCES })}
              </li>
            )}
            {documents.map(({ option, index }) => renderOption(option, index))}
          </ul>
        )}
      </div>
    </motion.div>
  );
}
