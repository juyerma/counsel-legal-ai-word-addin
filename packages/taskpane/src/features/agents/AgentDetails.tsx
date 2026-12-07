import { Button, makeStyles, Tab, TabList, tokens, Tooltip } from "@fluentui/react-components";
import { ArrowLeft20Regular, Play16Filled } from "@fluentui/react-icons";
import type { AgentHost, AgentInfo, Thread } from "@counsel/shared";
import { useEffect, useId, useRef, useState } from "react";
import type { AgentPrefs } from "../../agents/agentsStore";
import type { ApiClient } from "../../api/apiClient";
import { t, type StringKey } from "../../strings/t";
import { timeAgoLabel } from "../shared/timeAgo";
import { AgentActivity } from "./AgentActivity";
import { RunReason, StarButton } from "./AgentRow";

const useStyles = makeStyles({
  // The page scrolls edge to edge, with Run agent stuck to its bottom.
  root: {
    display: "flex",
    flexDirection: "column",
    flexGrow: 1,
    minHeight: 0,
    margin: "0 -12px",
    padding: "0 12px",
    overflowY: "auto",
  },
  top: { display: "flex", alignItems: "center", justifyContent: "space-between", margin: "0 -6px" },
  back: { minWidth: "32px", width: "32px", height: "32px" },
  category: { margin: "8px 0 0", color: "var(--c-muted)", fontSize: "12px", fontWeight: 600, lineHeight: "16px" },
  title: {
    margin: "2px 0 0",
    fontFamily: "var(--c-serif)",
    fontSize: "22px",
    fontWeight: tokens.fontWeightRegular,
    lineHeight: "28px",
    color: "var(--c-ink)",
    overflowWrap: "anywhere",
    // Focus lands here when the page opens, for screen readers; it isn't a control.
    outlineStyle: "none",
  },
  about: { margin: "8px 0 0", color: "var(--c-ink)", fontSize: "13px", lineHeight: "20px" },
  // It never shrinks when the page overflows.
  more: { alignSelf: "flex-start", flexShrink: 0, minWidth: 0, height: "32px", margin: "0 -8px", padding: "0 8px" },
  facts: { display: "flex", flexDirection: "column", gap: "8px", margin: "12px 0 0" },
  fact: { display: "grid", gridTemplateColumns: "88px minmax(0, 1fr)", columnGap: "12px", fontSize: "13px" },
  term: { color: "var(--c-muted)", lineHeight: "20px" },
  value: { gridColumn: 2, margin: 0, color: "var(--c-ink)", lineHeight: "20px" },
  // The tabs' text lines up with the page's.
  tabs: { margin: "12px -10px 0" },
  panel: { marginTop: "8px" },
  instructions: {
    display: "flex",
    flexDirection: "column",
    gap: "6px",
    margin: 0,
    paddingLeft: "18px",
    color: "var(--c-ink)",
    fontSize: "13px",
    lineHeight: "20px",
  },
  footer: {
    position: "sticky",
    bottom: 0,
    marginTop: "auto",
    padding: "16px 0 12px",
    backgroundColor: "var(--c-bg)",
  },
  run: { width: "100%", height: "36px" },
});

/** Descriptions longer than this are cut, with Show more. */
const ABOUT_MAX = 160;

/** `about` cut to at most `ABOUT_MAX` characters at the last whole word, without trailing punctuation, then "…". */
function shortAbout(about: string): string {
  const space = about.lastIndexOf(" ", ABOUT_MAX);
  const cut = space > 0 ? about.slice(0, space) : about.slice(0, ABOUT_MAX);
  return `${cut.replace(/[\s,;:.]+$/, "")}…`;
}

const HOST_LABELS: Record<AgentHost, StringKey> = {
  word: "agent.host.word",
  "outlook-read": "agent.host.outlookRead",
  "outlook-compose": "agent.host.outlookCompose",
};

type DetailsTab = "instructions" | "activity";

export type AgentDetailsProps = {
  agent: AgentInfo;
  prefs: AgentPrefs;
  /**
   * False while a run is active or an apply or reject is in flight: Run agent, and opening another thread from
   * Activity, are disabled, with the reason.
   */
  canRun: boolean;
  /** Where Activity loads the agent's saved threads from. */
  api: Pick<ApiClient, "listThreads" | "getThread">;
  /** The thread shown in Threads: its row in Activity shows it there rather than opening it again. */
  currentThreadId: string | undefined;
  /** The Agents tab shows: Activity loads again each time it shows again. */
  shown: boolean;
  onBack: () => void;
  onToggleStar: (id: string) => void;
  onRun: (agent: AgentInfo) => void;
  /** A thread was loaded from Activity to be opened in Threads. */
  onOpenThread: (thread: Thread) => void;
  /** The open thread's row in Activity was chosen: Threads is to show it. */
  onShowThread: () => void;
  /** Loads a fresh service config, for Activity's Retry once a load found the service gone. */
  onReconnect?: () => Promise<void>;
  /** The current time, for Last used and Activity. */
  now?: () => Date;
};

const currentTime = () => new Date();

/**
 * An agent's page: Back and the star, its category and name, the description (cut, with Show more, when long), where
 * it works, what it needs, how often and when the lawyer last ran it, then the tabs Instructions (shown first) and
 * Activity, and Run agent stuck to the bottom. Focus moves to the name when the page opens.
 */
export function AgentDetails({
  agent,
  prefs,
  canRun,
  api,
  currentThreadId,
  shown,
  onBack,
  onToggleStar,
  onRun,
  onOpenThread,
  onShowThread,
  onReconnect,
  now = currentTime,
}: AgentDetailsProps) {
  const styles = useStyles();
  const titleId = useId();
  const aboutId = useId();
  const tabsId = useId();
  const tabId = (value: DetailsTab) => `${tabsId}-${value}-tab`;
  const panelId = (value: DetailsTab) => `${tabsId}-${value}-panel`;
  const title = useRef<HTMLHeadingElement>(null);
  const [expanded, setExpanded] = useState(false);
  const [tab, setTab] = useState<DetailsTab>("instructions");
  useEffect(() => {
    title.current?.focus();
  }, []);

  const long = agent.about.length > ABOUT_MAX;
  const usage = Object.hasOwn(prefs.usage, agent.id) ? prefs.usage[agent.id] : undefined;
  const facts: { label: StringKey; values: string[] }[] = [
    { label: "agent.worksIn", values: agent.hosts.map((host) => t(HOST_LABELS[host])) },
    {
      label: "agent.needs",
      values: agent.needs.length > 0 ? agent.needs.map((need) => need.label) : [t("agent.needsNothing")],
    },
    { label: "agent.runs", values: [t("agent.runCount", { n: usage?.runs ?? 0 })] },
    {
      label: "agent.lastUsed",
      values: [usage === undefined ? t("agent.neverUsed") : timeAgoLabel(new Date(usage.lastUsedAt), now())],
    },
  ];

  return (
    <section className={styles.root} aria-labelledby={titleId}>
      <div className={styles.top}>
        <Tooltip content={t("agent.back")} relationship="label">
          <Button className={styles.back} appearance="subtle" icon={<ArrowLeft20Regular />} onClick={onBack} />
        </Tooltip>
        <StarButton
          name={agent.name}
          starred={prefs.starred.includes(agent.id)}
          onToggle={() => onToggleStar(agent.id)}
        />
      </div>
      <p className={styles.category}>{agent.category}</p>
      <h2 ref={title} id={titleId} className={styles.title} tabIndex={-1}>
        {agent.name}
      </h2>
      <p id={aboutId} className={styles.about}>
        {long && !expanded ? shortAbout(agent.about) : agent.about}
      </p>
      {long && (
        <Button
          className={styles.more}
          appearance="transparent"
          aria-expanded={expanded}
          aria-controls={aboutId}
          onClick={() => setExpanded(!expanded)}
        >
          {t(expanded ? "agent.showLess" : "agent.showMore")}
        </Button>
      )}
      <dl className={styles.facts}>
        {facts.map(({ label, values }) => (
          <div key={label} className={styles.fact}>
            <dt className={styles.term}>{t(label)}</dt>
            {values.map((value, index) => (
              <dd key={index} className={styles.value}>
                {value}
              </dd>
            ))}
          </div>
        ))}
      </dl>
      <TabList
        className={styles.tabs}
        selectedValue={tab}
        selectTabOnFocus
        onTabSelect={(_, data) => setTab(data.value === "activity" ? "activity" : "instructions")}
      >
        <Tab value="instructions" id={tabId("instructions")} aria-controls={panelId("instructions")}>
          {t("agent.instructions")}
        </Tab>
        <Tab value="activity" id={tabId("activity")} aria-controls={panelId("activity")}>
          {t("agent.activity")}
        </Tab>
      </TabList>
      <div className={styles.panel} role="tabpanel" id={panelId(tab)} aria-labelledby={tabId(tab)}>
        {tab === "activity" ? (
          <AgentActivity
            api={api}
            agentId={agent.id}
            currentThreadId={currentThreadId}
            canOpen={canRun}
            shown={shown}
            onOpenThread={onOpenThread}
            onShowThread={onShowThread}
            onReconnect={onReconnect}
            now={now}
          />
        ) : (
          agent.instructions.length > 0 && (
            <ul className={styles.instructions} aria-labelledby={tabId("instructions")}>
              {agent.instructions.map((instruction, index) => (
                <li key={index}>{instruction}</li>
              ))}
            </ul>
          )
        )}
      </div>
      <div className={styles.footer}>
        <RunReason busy={!canRun}>
          <Button
            className={styles.run}
            appearance="primary"
            icon={<Play16Filled />}
            disabledFocusable={!canRun}
            onClick={() => onRun(agent)}
          >
            {t("agent.runAgent")}
          </Button>
        </RunReason>
      </div>
    </section>
  );
}
