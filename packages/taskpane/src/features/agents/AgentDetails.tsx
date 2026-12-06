import { Button, makeStyles, tokens, Tooltip } from "@fluentui/react-components";
import { ArrowLeft20Regular, Play16Filled } from "@fluentui/react-icons";
import type { AgentHost, AgentInfo } from "@counsel/shared";
import { useEffect, useId, useRef, useState } from "react";
import type { AgentPrefs } from "../../agents/agentsStore";
import { t, type StringKey } from "../../strings/t";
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
  more: { alignSelf: "flex-start", minWidth: 0, height: "32px", margin: "0 -8px", padding: "0 8px" },
  facts: { display: "flex", flexDirection: "column", gap: "8px", margin: "12px 0 0" },
  fact: { display: "grid", gridTemplateColumns: "88px minmax(0, 1fr)", columnGap: "12px", fontSize: "13px" },
  term: { color: "var(--c-muted)", lineHeight: "20px" },
  value: { gridColumn: 2, margin: 0, color: "var(--c-ink)", lineHeight: "20px" },
  heading: { margin: "20px 0 4px", color: "var(--c-ink)", fontSize: "13px", fontWeight: 600, lineHeight: "20px" },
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

const MINUTE_MS = 60_000;
const HOUR_MS = 60 * MINUTE_MS;
const DAY_MS = 24 * HOUR_MS;

const relativeTime = new Intl.RelativeTimeFormat("en", { numeric: "auto" });

const startOfDay = (date: Date) => new Date(date.getFullYear(), date.getMonth(), date.getDate()).getTime();

/**
 * How long ago `then` was, as a sentence-case phrase: "Now" or minutes within the hour, hours the same day, then
 * calendar days ("Yesterday"), weeks, months and years. A time after `now` (a clock change) reads as now.
 */
function lastUsedLabel(then: Date, now: Date): string {
  const elapsed = Math.max(0, now.getTime() - then.getTime());
  // Rounded: a day with a daylight saving change isn't 24 hours long.
  const days = Math.max(0, Math.round((startOfDay(now) - startOfDay(then)) / DAY_MS));
  let phrase: string;
  if (elapsed < MINUTE_MS) phrase = relativeTime.format(0, "second");
  else if (elapsed < HOUR_MS) phrase = relativeTime.format(-Math.floor(elapsed / MINUTE_MS), "minute");
  else if (days === 0) phrase = relativeTime.format(-Math.floor(elapsed / HOUR_MS), "hour");
  else if (days < 7) phrase = relativeTime.format(-days, "day");
  else if (days < 30) phrase = relativeTime.format(-Math.floor(days / 7), "week");
  else if (days < 365) phrase = relativeTime.format(-Math.floor(days / 30), "month");
  else phrase = relativeTime.format(-Math.floor(days / 365), "year");
  return phrase.charAt(0).toUpperCase() + phrase.slice(1);
}

export type AgentDetailsProps = {
  agent: AgentInfo;
  prefs: AgentPrefs;
  /** False while a run is active: Run agent is disabled, with the reason. */
  canRun: boolean;
  onBack: () => void;
  onToggleStar: (id: string) => void;
  onRun: (agent: AgentInfo) => void;
  /** The current time, for Last used. */
  now?: () => Date;
};

const currentTime = () => new Date();

/**
 * An agent's page: Back and the star, its category and name, the description (cut, with Show more, when long), where
 * it works, what it needs, how often and when the lawyer last ran it, its instructions, and Run agent stuck to the
 * bottom. Focus moves to the name when the page opens.
 */
export function AgentDetails({
  agent,
  prefs,
  canRun,
  onBack,
  onToggleStar,
  onRun,
  now = currentTime,
}: AgentDetailsProps) {
  const styles = useStyles();
  const titleId = useId();
  const aboutId = useId();
  const instructionsId = useId();
  const title = useRef<HTMLHeadingElement>(null);
  const [expanded, setExpanded] = useState(false);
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
      values: [usage === undefined ? t("agent.neverUsed") : lastUsedLabel(new Date(usage.lastUsedAt), now())],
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
      {agent.instructions.length > 0 && (
        <>
          <h3 id={instructionsId} className={styles.heading}>
            {t("agent.instructions")}
          </h3>
          <ul className={styles.instructions} aria-labelledby={instructionsId}>
            {agent.instructions.map((instruction, index) => (
              <li key={index}>{instruction}</li>
            ))}
          </ul>
        </>
      )}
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
