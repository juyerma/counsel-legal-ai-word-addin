import { makeStyles, mergeClasses } from "@fluentui/react-components";
import type { AgentInfo } from "@counsel/shared";
import { motion } from "motion/react";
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
    maxHeight: "240px",
    overflowY: "auto",
    padding: "6px",
    boxSizing: "border-box",
    border: "1px solid var(--c-line)",
    borderRadius: "var(--c-radius-card)",
    backgroundColor: "var(--c-surface)",
    boxShadow: "0 8px 24px rgba(0, 0, 0, 0.08)",
  },
  heading: {
    padding: "4px 8px 6px",
    color: "var(--c-muted)",
    fontSize: "11px",
    fontWeight: 600,
    letterSpacing: "0.04em",
    textTransform: "uppercase",
  },
  list: { listStyleType: "none", margin: 0, padding: 0 },
  option: {
    display: "flex",
    flexDirection: "column",
    justifyContent: "center",
    gap: "2px",
    minHeight: "40px",
    padding: "6px 8px",
    borderRadius: "var(--c-radius-btn)",
    cursor: "pointer",
  },
  // Not by colour alone: the active option is also outlined in ink (an outline survives forced colours).
  active: { backgroundColor: "var(--c-soft)", outline: "2px solid var(--c-ink)", outlineOffset: "-2px" },
  name: { color: "var(--c-chip-ink)", fontSize: "13px", fontWeight: 600, lineHeight: "18px" },
  description: { color: "var(--c-muted)", fontSize: "12px", lineHeight: "16px" },
});

/** The DOM id of `agent`'s option in the menu `menuId`, for `aria-activedescendant`. */
export const agentOptionId = (menuId: string, agent: AgentInfo) => `${menuId}-${agent.id}`;

export type AgentMenuProps = {
  id: string;
  /** Never empty: the composer closes the menu when nothing matches. */
  agents: readonly AgentInfo[];
  activeIndex: number;
  onPick: (agent: AgentInfo) => void;
  onActivate: (index: number) => void;
};

/**
 * The `@` menu above the composer, while the textbox has focus. Focus stays in the textbox, which moves the active
 * option with ↑↓ and picks it with Enter; pressing an option picks it too.
 */
export function AgentMenu({ id, agents, activeIndex, onPick, onActivate }: AgentMenuProps) {
  const styles = useStyles();
  const reduced = usePrefersReducedMotion();
  return (
    <motion.div
      className={styles.root}
      variants={enterVariants(reduced)}
      initial={enterFrom(reduced)}
      animate="visible"
    >
      <div className={styles.heading} aria-hidden="true">
        {t("composer.agents")}
      </div>
      <ul id={id} role="listbox" aria-label={t("composer.agents")} className={styles.list}>
        {agents.map((agent, index) => (
          <li
            key={agent.id}
            id={agentOptionId(id, agent)}
            role="option"
            aria-selected={index === activeIndex}
            className={mergeClasses(styles.option, index === activeIndex && styles.active)}
            // Picks on press and keeps focus (and the caret) in the textbox, which would otherwise blur and close the
            // menu before the click. Assistive technology may send only a click, which picks too.
            onMouseDown={(event) => {
              event.preventDefault();
              if (event.button === 0) onPick(agent);
            }}
            onMouseEnter={() => onActivate(index)}
            onClick={() => onPick(agent)}
          >
            <span className={styles.name}>{agent.name}</span>
            <span className={styles.description}>{agent.description}</span>
          </li>
        ))}
      </ul>
    </motion.div>
  );
}
