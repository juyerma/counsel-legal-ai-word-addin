import { Button, makeStyles, mergeClasses, ToggleButton, Tooltip } from "@fluentui/react-components";
import { Play16Filled, StarFilled, StarRegular } from "@fluentui/react-icons";
import type { AgentInfo } from "@counsel/shared";
import { useId, useRef, useState, type MouseEvent, type ReactElement } from "react";
import { t } from "../../strings/t";

/** The row's actions, as they show on hover and while focus is in the row: over a fade into the row's background. */
const ACTIONS_SHOWN = { backgroundImage: "linear-gradient(to right, transparent, var(--c-soft) 16px)" };

/** A row action once shown: visible, and it takes clicks and taps. */
const ACTION_SHOWN = { opacity: 1, pointerEvents: "auto" } as const;

const useStyles = makeStyles({
  row: {
    position: "relative",
    display: "flex",
    alignItems: "center",
    gap: "10px",
    minHeight: "52px",
    padding: "8px",
    boxSizing: "border-box",
    borderRadius: "var(--c-radius-btn)",
    cursor: "pointer",
    ":hover": { backgroundColor: "var(--c-soft)" },
    ":focus-within": { backgroundColor: "var(--c-soft)" },
    ":hover [data-agent-actions]": ACTIONS_SHOWN,
    ":focus-within [data-agent-actions]": ACTIONS_SHOWN,
    ":hover [data-agent-action]": ACTION_SHOWN,
    ":focus-within [data-agent-action]": ACTION_SHOWN,
  },
  tile: {
    display: "inline-flex",
    alignItems: "center",
    justifyContent: "center",
    flexShrink: 0,
    width: "32px",
    height: "32px",
    borderRadius: "var(--c-radius-btn)",
    backgroundColor: "var(--c-chip)",
    color: "var(--c-chip-ink)",
    fontSize: "11px",
    fontWeight: 600,
    letterSpacing: "0.02em",
    userSelect: "none",
  },
  text: { display: "flex", flexDirection: "column", flexGrow: 1, minWidth: 0 },
  // The star always shows once starred: the text stops short of it.
  textBesideStar: { paddingRight: "36px", "@media (hover: none)": { paddingRight: 0 } },
  name: {
    alignSelf: "flex-start",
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
    cursor: "pointer",
    overflow: "hidden",
    textOverflow: "ellipsis",
    whiteSpace: "nowrap",
    ":focus-visible": { outline: "2px solid var(--c-ink)", outlineOffset: "2px" },
  },
  description: {
    color: "var(--c-muted)",
    fontSize: "12px",
    lineHeight: "16px",
    overflow: "hidden",
    textOverflow: "ellipsis",
    whiteSpace: "nowrap",
  },
  // Over the end of the text, where they show, so the description keeps the row's width while they're hidden. Without
  // hover (touch) they always show, beside the text.
  actions: {
    position: "absolute",
    top: "50%",
    right: "8px",
    transform: "translateY(-50%)",
    display: "flex",
    alignItems: "center",
    gap: "2px",
    paddingLeft: "16px",
    // The fade passes clicks to the row.
    pointerEvents: "none",
    "@media (hover: none)": { position: "static", flexShrink: 0, transform: "none", paddingLeft: 0 },
  },
  // Until shown, invisible and untouchable: a tap on an un-hovered row (a touch screen with a mouse too, so not
  // `hover: none`) is hit-tested before :hover applies, and must open the details, not an unseen Run. Tab still reaches
  // it, which shows it.
  action: { display: "inline-flex", opacity: 0, pointerEvents: "none", "@media (hover: none)": ACTION_SHOWN },
  shown: ACTION_SHOWN,
  run: { minWidth: 0, height: "32px", padding: "0 10px" },
  star: { minWidth: "32px", width: "32px", height: "32px" },
});

/** The first letter of each word of the name, at most three, for the agent's monogram tile. */
function initials(name: string): string {
  return name
    .split(/\s+/)
    .flatMap((word) => Array.from(word).slice(0, 1))
    .slice(0, 3)
    .join("")
    .toUpperCase();
}

export type RunReasonProps = {
  /** A run is active, so the agent can't run: the button is described by why, in a tooltip on hover and focus. */
  busy: boolean;
  /** The Run button: `disabledFocusable` while busy, so the reason stays reachable. */
  children: ReactElement;
};

/** Says why Run is unavailable while a run is active; nothing otherwise. */
export function RunReason({ busy, children }: RunReasonProps) {
  const [visible, setVisible] = useState(false);
  // A pointer or focus that arrived before the run started doesn't show the reason once it does.
  const [wasBusy, setWasBusy] = useState(busy);
  if (busy !== wasBusy) {
    setWasBusy(busy);
    setVisible(false);
  }
  return (
    <Tooltip
      content={t("agent.runBusy")}
      relationship={busy ? "description" : "inaccessible"}
      visible={busy && visible}
      onVisibleChange={(_, data) => setVisible(busy && data.visible)}
    >
      {children}
    </Tooltip>
  );
}

export type StarButtonProps = {
  name: string;
  starred: boolean;
  onToggle: () => void;
};

/** Stars or unstars the agent: named for what it does, pressed while starred, with a filled star. */
export function StarButton({ name, starred, onToggle }: StarButtonProps) {
  const styles = useStyles();
  return (
    <Tooltip content={t(starred ? "agent.unstar" : "agent.star", { name })} relationship="label">
      <ToggleButton
        className={styles.star}
        appearance="subtle"
        checked={starred}
        icon={starred ? <StarFilled /> : <StarRegular />}
        onClick={onToggle}
      />
    </Tooltip>
  );
}

export type AgentRowProps = {
  agent: AgentInfo;
  starred: boolean;
  /** False while a run is active. */
  canRun: boolean;
  /** Opens the agent's details; `from` is the row's name button, for focus to return to. */
  onOpen: (id: string, from: HTMLElement | null) => void;
  onToggleStar: (id: string) => void;
  onRun: (agent: AgentInfo) => void;
};

/**
 * An agent in the list: its monogram, name and one-line description, then Run and the star, shown on hover and while
 * focus is in the row (the star always once starred). A click anywhere on the row but its actions opens the details;
 * from the keyboard, the name is the button that does it.
 */
export function AgentRow({ agent, starred, canRun, onOpen, onToggleStar, onRun }: AgentRowProps) {
  const styles = useStyles();
  const descriptionId = useId();
  const nameButton = useRef<HTMLButtonElement>(null);
  const actions = useRef<HTMLDivElement>(null);
  const open = (event: MouseEvent) => {
    if (event.target instanceof Node && actions.current?.contains(event.target)) return;
    onOpen(agent.id, nameButton.current);
  };
  return (
    <li className={styles.row} onClick={open}>
      <span className={styles.tile} aria-hidden="true">
        {initials(agent.name)}
      </span>
      <span className={mergeClasses(styles.text, starred && styles.textBesideStar)}>
        <button ref={nameButton} type="button" className={styles.name} aria-describedby={descriptionId}>
          {agent.name}
        </button>
        <span id={descriptionId} className={styles.description}>
          {agent.description}
        </span>
      </span>
      <div ref={actions} className={styles.actions} data-agent-actions="">
        <span className={styles.action} data-agent-action="">
          <RunReason busy={!canRun}>
            <Button
              className={styles.run}
              appearance="primary"
              icon={<Play16Filled />}
              aria-label={t("agent.runNamed", { name: agent.name })}
              disabledFocusable={!canRun}
              onClick={() => onRun(agent)}
            >
              {t("agent.run")}
            </Button>
          </RunReason>
        </span>
        <span className={mergeClasses(styles.action, starred && styles.shown)} data-agent-action="">
          <StarButton name={agent.name} starred={starred} onToggle={() => onToggleStar(agent.id)} />
        </span>
      </div>
    </li>
  );
}
