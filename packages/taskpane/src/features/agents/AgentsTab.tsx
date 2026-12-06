import { Input, makeStyles, mergeClasses, ToggleButton, tokens } from "@fluentui/react-components";
import { Checkmark16Regular, Search16Regular } from "@fluentui/react-icons";
import type { AgentInfo } from "@counsel/shared";
import { useEffect, useId, useMemo, useRef, useState } from "react";
import { recentAgents, type AgentPrefs } from "../../agents/agentsStore";
import { t, type StringKey } from "../../strings/t";
import { AgentRow } from "./AgentRow";

const useStyles = makeStyles({
  // The tab scrolls edge to edge, so its scrollbar sits at the pane's edge.
  root: {
    display: "flex",
    flexDirection: "column",
    gap: "10px",
    flexGrow: 1,
    minHeight: 0,
    margin: "0 -12px",
    padding: "0 12px 12px",
    overflowY: "auto",
  },
  hidden: { display: "none" },
  title: {
    margin: "4px 0 0",
    // Focus lands here on Back when the agent opened is no longer listed; it isn't a control.
    outlineStyle: "none",
    fontFamily: "var(--c-serif)",
    fontSize: "22px",
    fontWeight: tokens.fontWeightRegular,
    lineHeight: "28px",
    color: "var(--c-ink)",
  },
  pills: { display: "flex", flexWrap: "wrap", gap: "6px" },
  pill: {
    minWidth: 0,
    minHeight: "32px",
    padding: "0 12px",
    border: "1px solid var(--c-line)",
    borderRadius: "999px",
    backgroundColor: "var(--c-surface)",
    color: "var(--c-ink)",
    fontSize: "13px",
    fontWeight: 400,
    ":hover": { backgroundColor: "var(--c-soft)", border: "1px solid var(--c-line)", color: "var(--c-ink)" },
    ":hover:active": { backgroundColor: "var(--c-line)", border: "1px solid var(--c-line)", color: "var(--c-ink)" },
  },
  // Not by colour alone: the chosen pill also has a check and is pressed.
  pillChosen: {
    border: "1px solid var(--c-primary)",
    backgroundColor: "var(--c-primary)",
    color: "var(--c-on-primary)",
    fontWeight: 600,
    ":hover": {
      border: "1px solid var(--c-primary)",
      backgroundColor: "var(--c-primary)",
      color: "var(--c-on-primary)",
    },
    ":hover:active": {
      border: "1px solid var(--c-primary)",
      backgroundColor: "var(--c-primary)",
      color: "var(--c-on-primary)",
    },
  },
  section: { display: "flex", flexDirection: "column", gap: "2px" },
  heading: {
    margin: "6px 0 2px",
    color: "var(--c-muted)",
    fontSize: "12px",
    fontWeight: 600,
    lineHeight: "16px",
  },
  list: { display: "flex", flexDirection: "column", gap: "2px", margin: 0, padding: 0, listStyleType: "none" },
  notice: { margin: "8px 0", color: "var(--c-muted)", fontSize: "13px", lineHeight: "20px" },
});

type AgentFilter = "all" | "starred" | "word" | "outlook";

/** In the order the pills show them. */
const FILTERS: readonly AgentFilter[] = ["all", "starred", "word", "outlook"];

const FILTER_LABELS: Record<AgentFilter, StringKey> = {
  all: "agents.filter.all",
  starred: "agents.filter.starred",
  word: "agents.filter.word",
  outlook: "agents.filter.outlook",
};

function passesFilter(agent: AgentInfo, filter: AgentFilter, starred: readonly string[]): boolean {
  switch (filter) {
    case "all":
      return true;
    case "starred":
      return starred.includes(agent.id);
    case "word":
      return agent.hosts.includes("word");
    case "outlook":
      return agent.hosts.includes("outlook-read") || agent.hosts.includes("outlook-compose");
  }
}

/** `query` is lower case. */
const matchesQuery = (agent: AgentInfo, query: string) =>
  agent.name.toLowerCase().includes(query) || agent.description.toLowerCase().includes(query);

const byName = (a: AgentInfo, b: AgentInfo) => a.name.localeCompare(b.name, "en");

export type AgentsTabProps = {
  /** The service's catalog; undefined while it loads, empty when it couldn't load. */
  agents: readonly AgentInfo[] | undefined;
  prefs: AgentPrefs;
  /** False while a run is active: Run is disabled, with the reason. */
  canRun: boolean;
  onOpen: (id: string) => void;
  onToggleStar: (id: string) => void;
  onRun: (agent: AgentInfo) => void;
  /**
   * An agent's details show in the list's place. The list keeps its search and filter meanwhile, and focus returns to
   * the agent opened when it shows again (to the title if that agent is no longer listed).
   */
  hidden?: boolean;
};

/**
 * The Agents tab's list: a search on name and description, the filter pills, and the agents by name. With All and no
 * search, the recently used agents come first.
 */
export function AgentsTab({ agents, prefs, canRun, onOpen, onToggleStar, onRun, hidden = false }: AgentsTabProps) {
  const styles = useStyles();
  const titleId = useId();
  const recentId = useId();
  const allId = useId();
  const [query, setQuery] = useState("");
  const [filter, setFilter] = useState<AgentFilter>("all");
  const opener = useRef<HTMLElement | null>(null);
  const title = useRef<HTMLHeadingElement>(null);

  const sorted = useMemo(() => [...(agents ?? [])].sort(byName), [agents]);
  const recent = useMemo(() => recentAgents({ agents, prefs }), [agents, prefs]);
  const search = query.trim().toLowerCase();
  const browsing = filter === "all" && search === "";
  const matches = sorted.filter((agent) => passesFilter(agent, filter, prefs.starred) && matchesQuery(agent, search));

  // Back to the list: focus returns to the agent opened, or to the title if it's no longer listed (say, unstarred
  // under Starred), rather than falling to the page.
  const wasHidden = useRef(hidden);
  useEffect(() => {
    if (wasHidden.current && !hidden) {
      if (opener.current?.isConnected) opener.current.focus();
      else title.current?.focus();
    }
    wasHidden.current = hidden;
  }, [hidden]);

  const open = (id: string, from: HTMLElement | null) => {
    opener.current = from;
    onOpen(id);
  };
  const renderList = (list: readonly AgentInfo[], labelledBy: string) => (
    <ul className={styles.list} aria-labelledby={labelledBy}>
      {list.map((agent) => (
        <AgentRow
          key={agent.id}
          agent={agent}
          starred={prefs.starred.includes(agent.id)}
          canRun={canRun}
          onOpen={open}
          onToggleStar={onToggleStar}
          onRun={onRun}
        />
      ))}
    </ul>
  );

  return (
    <div className={mergeClasses(styles.root, hidden && styles.hidden)} hidden={hidden}>
      <h2 ref={title} id={titleId} className={styles.title} tabIndex={-1}>
        {t("agents.title")}
      </h2>
      {agents !== undefined && agents.length === 0 && <p className={styles.notice}>{t("agents.unavailable")}</p>}
      {agents !== undefined && agents.length > 0 && (
        <>
          <Input
            type="search"
            aria-label={t("agents.search")}
            contentBefore={<Search16Regular />}
            value={query}
            onChange={(_, data) => setQuery(data.value)}
          />
          <div className={styles.pills} role="group" aria-label={t("agents.filters")}>
            {FILTERS.map((value) => {
              const chosen = value === filter;
              return (
                <ToggleButton
                  key={value}
                  className={mergeClasses(styles.pill, chosen && styles.pillChosen)}
                  shape="circular"
                  checked={chosen}
                  icon={chosen ? <Checkmark16Regular /> : undefined}
                  onClick={() => setFilter(value)}
                >
                  {t(FILTER_LABELS[value])}
                </ToggleButton>
              );
            })}
          </div>
          {browsing ? (
            <>
              {recent.length > 0 && (
                <section className={styles.section}>
                  <h3 id={recentId} className={styles.heading}>
                    {t("agents.recent")}
                  </h3>
                  {renderList(recent, recentId)}
                </section>
              )}
              <section className={styles.section}>
                <h3 id={allId} className={styles.heading}>
                  {t("agents.all")}
                </h3>
                {renderList(sorted, allId)}
              </section>
            </>
          ) : matches.length > 0 ? (
            renderList(matches, titleId)
          ) : (
            <p className={styles.notice}>{t("agents.noMatch")}</p>
          )}
        </>
      )}
    </div>
  );
}
