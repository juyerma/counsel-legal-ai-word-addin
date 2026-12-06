import { makeStyles, Tab, TabList } from "@fluentui/react-components";
import { motion } from "motion/react";
import { useLayoutEffect, useRef, useState, type ReactNode } from "react";
import { t, type StringKey } from "../strings/t";
import { EASE, TAB_S, TAB_SLIDE_PX } from "../theme/motion";
import { usePrefersReducedMotion } from "../theme/reducedMotion";

export type PaneTab = "threads" | "agents" | "library";

/** In the order the tab bar shows them, left to right. */
const PANE_TABS: readonly PaneTab[] = ["threads", "agents", "library"];

const LABELS: Record<PaneTab, StringKey> = {
  threads: "tabs.threads",
  agents: "tabs.agents",
  library: "tabs.library",
};

// The pane has one tab bar, so its ids are fixed.
const tabId = (tab: PaneTab) => `counsel-tab-${tab}`;
const panelId = (tab: PaneTab) => `counsel-tabpanel-${tab}`;

const useStyles = makeStyles({
  bar: {
    flexShrink: 0,
    // Edge to edge under the pane's content.
    margin: "0 -12px",
    borderTop: "1px solid var(--c-line)",
    backgroundColor: "var(--c-surface)",
  },
  tab: { flexBasis: 0, flexGrow: 1, justifyContent: "center" },
  // A border rather than a background, so forced colours keep it.
  dot: {
    display: "inline-block",
    width: 0,
    height: 0,
    marginLeft: "6px",
    verticalAlign: "middle",
    border: "3px solid var(--c-ink)",
    borderRadius: "50%",
  },
  panel: { gridArea: "1 / 1", display: "flex", flexDirection: "column", gap: "8px", minWidth: 0, minHeight: 0 },
});

export type PaneTabsProps = {
  selected: PaneTab;
  onSelect: (tab: PaneTab) => void;
  /** A run waits for the lawyer to answer a question: off Threads, its tab shows a dot and says so. */
  hasOpenQuestion: boolean;
};

/** The tab bar at the bottom of the pane. Arrow keys move between the tabs and select them. */
export function PaneTabs({ selected, onSelect, hasOpenQuestion }: PaneTabsProps) {
  const styles = useStyles();
  const questionWaiting = hasOpenQuestion && selected !== "threads";
  return (
    <TabList
      className={styles.bar}
      selectedValue={selected}
      selectTabOnFocus
      onTabSelect={(_, data) => {
        const tab = PANE_TABS.find((value) => value === data.value);
        if (tab !== undefined) onSelect(tab);
      }}
    >
      {PANE_TABS.map((tab) => {
        const waiting = tab === "threads" && questionWaiting;
        return (
          <Tab
            key={tab}
            className={styles.tab}
            value={tab}
            id={tabId(tab)}
            aria-controls={panelId(tab)}
            aria-label={waiting ? t("tabs.threadsQuestionWaiting") : undefined}
          >
            {t(LABELS[tab])}
            {waiting && <span className={styles.dot} aria-hidden="true" />}
          </Tab>
        );
      })}
    </TabList>
  );
}

export type TabPanelProps = {
  tab: PaneTab;
  selected: PaneTab;
  children?: ReactNode;
};

/**
 * A tab's content. Every panel stays mounted, so what it holds outlives a switch; the panels stack in one grid cell of
 * their container. A switch cross-fades them with a slide toward the tab chosen, at once with reduced motion. A panel
 * that isn't shown is inert and hidden from assistive technology at once, and invisible once it has faded out.
 */
export function TabPanel({ tab, selected, children }: TabPanelProps) {
  const styles = useStyles();
  const reduced = usePrefersReducedMotion();
  const panel = useRef<HTMLDivElement>(null);
  const shown = tab === selected;
  const [wasShown, setWasShown] = useState(shown);
  /** Another tab was chosen and this one is still fading out. */
  const [fading, setFading] = useState(false);
  if (shown !== wasShown) {
    setWasShown(shown);
    setFading(!shown && !reduced);
  }
  useLayoutEffect(() => {
    if (panel.current !== null) panel.current.inert = !shown;
  }, [shown]);
  // Panels before the shown one wait on its left, the others on its right.
  const side = PANE_TABS.indexOf(tab) < PANE_TABS.indexOf(selected) ? -1 : 1;
  return (
    <motion.div
      ref={panel}
      role="tabpanel"
      id={panelId(tab)}
      aria-labelledby={tabId(tab)}
      aria-hidden={shown ? undefined : true}
      className={styles.panel}
      style={{
        visibility: shown || fading ? "visible" : "hidden",
        pointerEvents: shown ? undefined : "none",
      }}
      initial={false}
      animate={shown ? { opacity: 1, x: 0 } : { opacity: 0, x: reduced ? 0 : side * TAB_SLIDE_PX }}
      transition={{ duration: reduced ? 0 : TAB_S, ease: EASE }}
      onAnimationComplete={() => setFading(false)}
    >
      {children}
    </motion.div>
  );
}
