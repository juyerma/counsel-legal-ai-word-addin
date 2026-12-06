import {
  Button,
  Input,
  makeStyles,
  mergeClasses,
  MessageBar,
  MessageBarActions,
  MessageBarBody,
  Spinner,
  tokens,
} from "@fluentui/react-components";
import { Search16Regular } from "@fluentui/react-icons";
import type { LibraryDocSummary, LibrarySearchResult, Matter } from "@counsel/shared";
import { useEffect, useId, useRef, useState } from "react";
import { useStore, type StoreApi } from "zustand";
import type { ApiClient } from "../../api/apiClient";
import { MAX_SOURCES, type ComposerState, type SourceRef } from "../../composer/composerStore";
import { t, type StringKey } from "../../strings/t";
import { FilterPill } from "../shared/FilterPill";
import { LibraryPreview } from "./LibraryPreview";
import { LibraryResult } from "./LibraryResult";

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
  header: { display: "flex", alignItems: "center", justifyContent: "space-between", gap: "8px", margin: "4px 0 0" },
  title: {
    margin: 0,
    // Focus lands here on Back when the document opened is no longer listed; it isn't a control.
    outlineStyle: "none",
    fontFamily: "var(--c-serif)",
    fontSize: "22px",
    fontWeight: tokens.fontWeightRegular,
    lineHeight: "28px",
    color: "var(--c-ink)",
  },
  pills: { display: "flex", flexWrap: "wrap", gap: "6px" },
  list: { display: "flex", flexDirection: "column", gap: "2px", margin: 0, padding: 0, listStyleType: "none" },
  notice: { margin: "8px 0", color: "var(--c-muted)", fontSize: "13px", lineHeight: "20px" },
});

/** Typing searches once it pauses this long. */
const SEARCH_DEBOUNCE_MS = 200;
/** The longest query the service takes. */
const MAX_QUERY_LENGTH = 200;
/** The most results the service returns: the whole Library, for an empty query. */
const SEARCH_LIMIT = 50;

/** A single-select filter: the document's matter, or one type. */
type LibraryFilter = "matter" | "precedent" | "playbook" | "clauseBank";

/** In the order the pills show them. */
const FILTERS: readonly LibraryFilter[] = ["matter", "precedent", "playbook", "clauseBank"];

const FILTER_LABELS: Record<LibraryFilter, StringKey> = {
  matter: "library.filter.matter",
  precedent: "library.filter.precedents",
  playbook: "library.filter.playbooks",
  clauseBank: "library.filter.clauseBank",
};

/** The last search: its results stay while the next one runs; a failure clears them. */
type SearchState = { results?: LibrarySearchResult[]; loading: boolean; failed: boolean };

const sourceRef = ({ id, title, fileName, type }: LibraryDocSummary): SourceRef => ({ id, title, fileName, type });

export type LibraryTabProps = {
  api: Pick<ApiClient, "searchLibrary" | "getLibraryDoc">;
  /** What the lawyer is composing: Add attaches documents to it, as sources of the current or next thread. */
  composer: StoreApi<ComposerState>;
  /** The document's matter: This matter searches its documents, and can't be chosen without one. */
  matterId: string | undefined;
  /** The Library's matters, for their names; undefined while they load. */
  matters: readonly Matter[] | undefined;
};

/**
 * The Library tab: a full-text search (as typing pauses; only the latest search's answer counts), single-select filter
 * pills, and the results, each with Add. A result opens its preview in the list's place; the list keeps its query and
 * filter meanwhile, and focus returns to the result opened on Back (to the title if it's no longer listed).
 */
export function LibraryTab({ api, composer, matterId, matters }: LibraryTabProps) {
  const styles = useStyles();
  const titleId = useId();
  const title = useRef<HTMLHeadingElement>(null);
  const searchBox = useRef<HTMLInputElement>(null);
  const retryButton = useRef<HTMLButtonElement>(null);
  const opener = useRef<HTMLElement | null>(null);
  const sources = useStore(composer, (state) => state.sources);
  /** The search box's text. */
  const [query, setQuery] = useState("");
  /** The words searched for: the search box's, once typing pauses. */
  const [searched, setSearched] = useState("");
  const [filter, setFilter] = useState<LibraryFilter>();
  const [attempt, setAttempt] = useState(0);
  const [search, setSearch] = useState<SearchState>({ loading: true, failed: false });
  const [opened, setOpened] = useState<LibrarySearchResult>();

  // The matter went away: so does its filter.
  if (filter === "matter" && matterId === undefined) setFilter(undefined);
  const matter = filter === "matter" ? matterId : undefined;
  const type = filter === "matter" ? undefined : filter;

  useEffect(() => {
    const words = query.trim();
    if (words === searched) return;
    const timer = setTimeout(() => setSearched(words), SEARCH_DEBOUNCE_MS);
    return () => clearTimeout(timer);
  }, [query, searched]);

  // Only the latest search counts: an older one's late answer, or failure, is dropped.
  const searches = useRef(0);
  useEffect(() => {
    const request = ++searches.current;
    setSearch((current) => (current.loading ? current : { ...current, loading: true }));
    void api
      .searchLibrary({
        q: searched.slice(0, MAX_QUERY_LENGTH),
        ...(matter === undefined ? {} : { matter }),
        ...(type === undefined ? {} : { type }),
        limit: SEARCH_LIMIT,
      })
      .then(
        ({ results }) => {
          if (request !== searches.current) return;
          // Retry goes away with the notice: focus moves on to the search box rather than falling to the page.
          if (retryButton.current !== null && document.activeElement === retryButton.current) {
            searchBox.current?.focus();
          }
          setSearch({ results, loading: false, failed: false });
        },
        () => {
          if (request === searches.current) setSearch({ loading: false, failed: true });
        },
      );
  }, [api, searched, matter, type, attempt]);

  // Back to the list: focus returns to the result opened, or to the title if it's no longer listed (say, the matter
  // changed meanwhile), rather than falling to the page.
  const wasOpen = useRef(false);
  useEffect(() => {
    const isOpen = opened !== undefined;
    if (wasOpen.current && !isOpen) {
      if (opener.current?.isConnected) opener.current.focus();
      else title.current?.focus();
    }
    wasOpen.current = isOpen;
  }, [opened]);

  // A filter applies at once, with the words typed so far.
  const choose = (value: LibraryFilter) => {
    setFilter(value === filter ? undefined : value);
    setSearched(query.trim());
  };
  const open = (result: LibrarySearchResult, from: HTMLElement | null) => {
    opener.current = from;
    setOpened(result);
  };
  const isAttached = (id: string) => sources.some((source) => source.id === id);
  const full = sources.length >= MAX_SOURCES;
  const toggle = (doc: LibraryDocSummary) => {
    const draft = composer.getState();
    if (draft.sources.some((source) => source.id === doc.id)) draft.removeSource(doc.id);
    else draft.addSource(sourceRef(doc));
  };
  const { results, loading, failed } = search;

  return (
    <>
      <div className={mergeClasses(styles.root, opened !== undefined && styles.hidden)} hidden={opened !== undefined}>
        <div className={styles.header}>
          <h2 ref={title} id={titleId} className={styles.title} tabIndex={-1}>
            {t("library.title")}
          </h2>
          {loading && <Spinner size="extra-tiny" aria-label={t("library.searching")} />}
        </div>
        <Input
          ref={searchBox}
          type="search"
          aria-label={t("library.search")}
          contentBefore={<Search16Regular />}
          value={query}
          onChange={(_, data) => setQuery(data.value)}
        />
        <div className={styles.pills} role="group" aria-label={t("library.filters")}>
          {FILTERS.map((value) => (
            <FilterPill
              key={value}
              chosen={value === filter}
              disabledReason={value === "matter" && matterId === undefined ? t("library.pickMatter") : undefined}
              onClick={() => choose(value)}
            >
              {t(FILTER_LABELS[value])}
            </FilterPill>
          ))}
        </div>
        {failed ? (
          <MessageBar intent="error" layout="multiline">
            <MessageBarBody>{t("library.failed")}</MessageBarBody>
            <MessageBarActions>
              <Button ref={retryButton} disabledFocusable={loading} onClick={() => setAttempt((n) => n + 1)}>
                {t("boot.retry")}
              </Button>
            </MessageBarActions>
          </MessageBar>
        ) : results === undefined ? null : results.length === 0 ? (
          <p className={styles.notice}>{t("library.noMatch")}</p>
        ) : (
          <ul className={styles.list} aria-labelledby={titleId} aria-busy={loading}>
            {results.map((result) => (
              <LibraryResult
                key={result.id}
                result={result}
                matters={matters}
                attached={isAttached(result.id)}
                full={full}
                onOpen={open}
                onToggle={toggle}
              />
            ))}
          </ul>
        )}
      </div>
      {opened !== undefined && (
        <LibraryPreview
          key={opened.id}
          api={api}
          doc={opened}
          matters={matters}
          attached={isAttached(opened.id)}
          full={full}
          onToggle={() => toggle(opened)}
          onBack={() => setOpened(undefined)}
        />
      )}
    </>
  );
}
