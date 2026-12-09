import {
  Button,
  makeStyles,
  mergeClasses,
  MessageBar,
  MessageBarActions,
  MessageBarBody,
} from "@fluentui/react-components";
import type { AgentInfo, QuestionAnswer, Thread as SavedThread } from "@counsel/shared";
import { useCallback, useEffect, useRef, useState, type ReactNode, type RefObject } from "react";
import { useStore, type StoreApi } from "zustand";
import { createAgentsStore, type AgentsState } from "../agents/agentsStore";
import type { ApiClient } from "../api/apiClient";
import type { HostContext } from "../boot/boot";
import { createComposerStore, type ComposerState } from "../composer/composerStore";
import { AgentDetails } from "../features/agents/AgentDetails";
import { AgentsTab } from "../features/agents/AgentsTab";
import { Composer, type ComposerHandle, type ComposerInput } from "../features/composer/Composer";
import { HistoryPanel } from "../features/history/HistoryPanel";
import { LibraryTab } from "../features/library/LibraryTab";
import { QuestionCard } from "../features/questions/QuestionCard";
import { SettingsPanel } from "../features/settings/SettingsPanel";
import { ThreadView } from "../features/thread/ThreadView";
import { createLibraryStore, type LibraryState } from "../library/libraryStore";
import { createMatterStore, type MatterState } from "../matter/matterStore";
import { createLocalStore, type KeyValueStore } from "../platform/storage";
import { createSettingsStore, type SettingsState } from "../settings/settingsStore";
import { t } from "../strings/t";
import { createSuggestionActions, type SuggestionActions } from "../thread/suggestionActions";
import { createThreadSync } from "../thread/threadSync";
import {
  canStartNewThread,
  createThreadStore,
  openQuestions,
  type ThreadRun,
  type ThreadState,
} from "../thread/threadStore";
import { MatterPicker } from "./MatterPicker";
import { PaneHeader } from "./PaneHeader";
import { PaneTabs, TabPanel, type PaneTab } from "./PaneTabs";

const useStyles = makeStyles({
  root: {
    display: "flex",
    flexDirection: "column",
    gap: "8px",
    height: "100vh",
    padding: "10px 12px 0",
    boxSizing: "border-box",
    // Tab content slides sideways as it switches; the pane never scrolls sideways for it.
    overflowX: "clip",
  },
  // The tabs' panels stack in this one cell.
  content: {
    display: "grid",
    gridTemplateRows: "minmax(0, 1fr)",
    gridTemplateColumns: "minmax(0, 1fr)",
    flexGrow: 1,
    minHeight: 0,
  },
  threadsTab: { display: "flex", flexDirection: "column", gap: "8px", flexGrow: 1, minWidth: 0, minHeight: 0 },
  hidden: { display: "none" },
  // The thread scrolls edge to edge, so its scrollbar sits at the pane's edge.
  thread: { display: "flex", flexDirection: "column", flexGrow: 1, minHeight: 0, margin: "0 -12px" },
  visuallyHidden: {
    position: "absolute",
    width: "1px",
    height: "1px",
    margin: "-1px",
    padding: 0,
    overflow: "hidden",
    clip: "rect(0 0 0 0)",
    whiteSpace: "nowrap",
    border: 0,
  },
});

export type AppProps = {
  host: HostContext;
  /** Kept for the pane's life: a reconnect points it at the new service config, so the thread keeps its runs. */
  api: ApiClient;
  /** Mock runner scenario for every run (dev and e2e only). */
  scenario?: string;
  /**
   * After a run found the Counsel service gone (unreachable, or it rejects the token): loads a fresh service config
   * into `api`, and rejects while the service is still unavailable. Without it, Retry just lets the lawyer ask again.
   */
  onReconnect?: () => Promise<void>;
  /** Keeps the lawyer's starred agents, agent usage and runner choice; the page's local storage by default. */
  storage?: KeyValueStore;
};

type Thread = { store: StoreApi<ThreadState>; actions: SuggestionActions };

/**
 * One thread store, with its suggestion actions and the sync that saves its suggestions' statuses, per mount. They
 * are created in the effect so that a remount (Strict Mode, Fast Refresh) gets fresh ones rather than ones its own
 * cleanup disposed. Each run asks for the runner chosen in `settings`. Unmounting stops an active run.
 */
function useThread(
  host: HostContext,
  api: ApiClient,
  scenario: string | undefined,
  settings: StoreApi<SettingsState>,
): Thread | undefined {
  const [thread, setThread] = useState<Thread>();
  useEffect(() => {
    const store = createThreadStore({ api, host, scenario, runner: () => settings.getState().runner });
    const actions = createSuggestionActions({ store, host });
    const sync = createThreadSync({ store, api });
    setThread({ store, actions });
    return () => {
      const state = store.getState();
      if (state.active) void state.cancel();
      state.dispose();
      actions.dispose();
      sync.dispose();
    };
  }, [host, api, scenario, settings]);
  return thread;
}

/** The pane's other stores. Unlike the thread they hold nothing to stop or dispose, so one set lasts the mount. */
type PaneStores = {
  agents: StoreApi<AgentsState>;
  composer: StoreApi<ComposerState>;
  matter: StoreApi<MatterState>;
  library: StoreApi<LibraryState>;
  settings: StoreApi<SettingsState>;
};

function usePaneStores(host: HostContext, api: ApiClient, storage: KeyValueStore | undefined): PaneStores {
  const [stores] = useState(() => {
    const local = storage ?? createLocalStore();
    return {
      agents: createAgentsStore({ api, store: local }),
      composer: createComposerStore(),
      matter: createMatterStore({ api, settings: host.settings }),
      library: createLibraryStore({ api }),
      settings: createSettingsStore(local),
    };
  });
  return stores;
}

/** Loads what the pane lists from the service: the agent catalog, the matters and the Library's documents. */
function loadCatalogs(stores: PaneStores): void {
  void stores.agents.getState().load();
  void stores.matter.getState().load();
  void stores.library.getState().load();
}

const catalog = (state: AgentsState) => state.agents;
const agentPrefs = (state: AgentsState) => state.prefs;
const libraryDocs = (state: LibraryState) => state.docs;
const documentMatter = (state: MatterState) => state.matterId;
const libraryMatters = (state: MatterState) => state.matters;
const isActive = (state: ThreadState) => state.active;
const isServiceLost = (state: ThreadState) => state.serviceLost;
const savedThreadId = (state: ThreadState) => state.threadId;
/** The last run while it streams and waits for the lawyer to answer a question. */
const askingRun = (state: ThreadState): ThreadRun | undefined => {
  const run = state.runs.at(-1);
  return run?.status === "streaming" && openQuestions(run).length > 0 ? run : undefined;
};
const isAsking = (state: ThreadState) => askingRun(state) !== undefined;

type ThreadsTabProps = {
  thread: Thread;
  stores: PaneStores;
  host: HostContext;
  /** The composer's handle, which the pane also focuses when an agent is run. */
  composer: RefObject<ComposerHandle>;
  /** The thread is what shows: its tab is the one shown, and neither History nor Settings shows in its place. */
  shown: boolean;
  /**
   * History or Settings shows in its place: the thread, its banner, question card and composer keep their state,
   * hidden.
   */
  hidden: boolean;
  onReconnect: (() => Promise<void>) | undefined;
  /** A Retry found the service again: the thread can ask, and its statuses are sent, again. */
  onReconnected: () => void;
};

/**
 * The thread, and the composer docked under it. While the service is lost, a banner with Retry sits above the
 * composer and nothing can be sent; everything that only touches the document (apply, discard, show, copy, Reject this
 * run) keeps working. While the run waits for answers, the question card sits above the composer. Once a run starts,
 * the composer empties and the run counts toward its agent's usage.
 */
function ThreadsTab({ thread, stores, host, composer, shown, hidden, onReconnect, onReconnected }: ThreadsTabProps) {
  const styles = useStyles();
  const { store, actions } = thread;
  const active = useStore(store, isActive);
  const serviceLost = useStore(store, isServiceLost);
  const asking = useStore(store, askingRun);
  const agents = useStore(stores.agents, catalog);
  const docs = useStore(stores.library, libraryDocs);
  const matterId = useStore(stores.matter, documentMatter);
  const [reconnecting, setReconnecting] = useState(false);
  const retryButton = useRef<HTMLButtonElement>(null);

  const send = useCallback(
    (input: ComposerInput) => {
      const state = store.getState();
      if (state.active || state.serviceLost) return;
      const { matterId: current } = stores.matter.getState();
      void state.send(current === undefined ? input : { ...input, matterId: current });
      stores.composer.getState().reset();
      if (input.agent !== undefined) stores.agents.getState().recordRun(input.agent.id);
    },
    [store, stores],
  );
  const stop = useCallback(() => void store.getState().cancel(), [store]);
  // A prompt pill replaces the prompt (the chips stay) and focuses it.
  const fillComposer = useCallback(
    (prompt: string) => {
      stores.composer.getState().setText(prompt);
      composer.current?.focus();
    },
    [stores, composer],
  );

  // The lawyer's last answer closes the question card: focus moves on to the prompt rather than falling to the page.
  const refocusComposer = useRef(false);
  useEffect(() => {
    if (asking !== undefined || !refocusComposer.current) return;
    refocusComposer.current = false;
    composer.current?.focus();
  }, [asking]);
  const answered = () => {
    if (askingRun(store.getState()) === undefined) refocusComposer.current = true;
  };
  const answerQuestion = (questionId: string, answer: QuestionAnswer) => {
    if (asking === undefined) return;
    void store.getState().answerQuestion(asking.localId, questionId, answer);
    answered();
  };
  const skipQuestions = () => {
    if (asking === undefined) return;
    void store.getState().skipQuestions(asking.localId);
    answered();
  };

  const reconnect = async () => {
    if (reconnecting) return;
    setReconnecting(true);
    try {
      await onReconnect?.();
    } catch {
      // Still unavailable: the banner stays for another Retry.
      return;
    } finally {
      setReconnecting(false);
    }
    // Retry goes away with the banner: focus moves on to the prompt, where the lawyer can send again.
    if (document.activeElement === retryButton.current) composer.current?.focus();
    onReconnected();
  };

  return (
    <div className={mergeClasses(styles.threadsTab, hidden && styles.hidden)} hidden={hidden}>
      <div className={styles.thread}>
        <ThreadView store={store} actions={actions} doc={host.document} onPickPrompt={fillComposer} />
      </div>
      {serviceLost && (
        <MessageBar intent="error" layout="multiline">
          <MessageBarBody>{t("boot.serviceUnavailable")}</MessageBarBody>
          <MessageBarActions>
            <Button ref={retryButton} disabledFocusable={reconnecting} onClick={() => void reconnect()}>
              {t("boot.retry")}
            </Button>
          </MessageBarActions>
        </MessageBar>
      )}
      {asking !== undefined && (
        <QuestionCard key={asking.localId} run={asking} onAnswer={answerQuestion} onSkipAll={skipQuestions} />
      )}
      {/* Hidden with its tab, or by History or Settings, the composer leaves Esc to what is shown. */}
      <Composer
        ref={composer}
        store={stores.composer}
        agents={agents}
        docs={docs}
        matterId={matterId}
        active={active}
        listensForEsc={shown}
        canSend={!serviceLost}
        onSend={send}
        onStop={stop}
      />
    </div>
  );
}

type AgentsPanelProps = {
  stores: PaneStores;
  api: ApiClient;
  /** The thread shown in Threads. */
  currentThreadId: string | undefined;
  /** The Agents tab shows. */
  shown: boolean;
  /** False while a run is active or an apply or reject is in flight. */
  canRun: boolean;
  onRun: (agent: AgentInfo) => void;
  /** A saved thread was loaded from an agent's Activity to be opened in Threads. */
  onOpenThread: (thread: SavedThread) => void;
  /** The open thread's row in an agent's Activity was chosen: Threads is to show it. */
  onShowThread: () => void;
  /** Loads a fresh service config, for Activity's Retry once a load found the service gone. */
  onReconnect: () => Promise<void>;
};

/** The Agents tab: the list, or in its place the details of the agent opened from it, until Back. */
function AgentsPanel({
  stores,
  api,
  currentThreadId,
  shown,
  canRun,
  onRun,
  onOpenThread,
  onShowThread,
  onReconnect,
}: AgentsPanelProps) {
  const agents = useStore(stores.agents, catalog);
  const prefs = useStore(stores.agents, agentPrefs);
  const [openId, setOpenId] = useState<string>();
  const opened = openId === undefined ? undefined : agents?.find((agent) => agent.id === openId);
  const toggleStar = useCallback((id: string) => stores.agents.getState().toggleStar(id), [stores]);
  const back = useCallback(() => setOpenId(undefined), []);
  return (
    <>
      <AgentsTab
        agents={agents}
        prefs={prefs}
        canRun={canRun}
        hidden={opened !== undefined}
        onOpen={setOpenId}
        onToggleStar={toggleStar}
        onRun={onRun}
      />
      {opened !== undefined && (
        <AgentDetails
          key={opened.id}
          agent={opened}
          prefs={prefs}
          canRun={canRun}
          api={api}
          currentThreadId={currentThreadId}
          shown={shown}
          onBack={back}
          onToggleStar={toggleStar}
          onRun={onRun}
          onOpenThread={onOpenThread}
          onShowThread={onShowThread}
          onReconnect={onReconnect}
        />
      )}
    </>
  );
}

/**
 * What the pane's own live region says: that a question waits, when a run starts asking while the thread doesn't show
 * (another tab, History or Settings shows; the hidden thread's live regions, the question card's among them, aren't
 * announced then). Once per round of questions; it clears once the thread shows or the round ends.
 */
function useQuestionAnnouncement(asking: boolean, threadShown: boolean): string {
  const [seen, setSeen] = useState({ asking, threadShown });
  const [announcement, setAnnouncement] = useState("");
  if (asking !== seen.asking || threadShown !== seen.threadShown) {
    setSeen({ asking, threadShown });
    if (asking && !seen.asking && !threadShown) setAnnouncement(t("tabs.questionAnnouncement"));
    else if (!asking || threadShown) setAnnouncement("");
  }
  return announcement;
}

type PaneProps = {
  thread: Thread;
  stores: PaneStores;
  host: HostContext;
  api: ApiClient;
  /** The header's matter picker. */
  matter: ReactNode;
  onReconnect: (() => Promise<void>) | undefined;
  onReconnected: () => void;
};

/**
 * What shows on the Threads tab in the thread's place while it is open: History, with the document's key (which it
 * lists this document's threads by), or Settings.
 */
type ThreadsPanel = { name: "history"; docKey: string | undefined } | { name: "settings" };

/** Where focus moves once it shows: the composer, or the History or Settings button. */
type FocusTarget = "composer" | ThreadsPanel["name"];

/**
 * The header, the content of the tab chosen, and the tab bar. Every tab keeps its content while another is shown.
 * Running an agent from the Agents tab opens Threads (a new thread if this one has runs) with the agent chip and its
 * starter prompt in the composer, which takes focus. History and Settings open on the Threads tab in the thread's
 * place, each in place of the other; History opens with the document's key as far as it is known (it never makes
 * one). Either closes with Back or Esc (focus returns to its button), with New thread, or when an agent is run;
 * History also once a thread is opened from it (focus moves to the composer). A thread opened from an agent's
 * Activity, or the open thread's row there, shows in Threads in their place, and focus moves to the composer.
 */
function Pane({ thread, stores, host, api, matter, onReconnect, onReconnected }: PaneProps) {
  const styles = useStyles();
  const [tab, setTab] = useState<PaneTab>("threads");
  const [panel, setPanel] = useState<ThreadsPanel>();
  const historyShown = panel?.name === "history" && tab === "threads";
  const settingsShown = panel?.name === "settings" && tab === "threads";
  const threadShown = tab === "threads" && panel === undefined;
  const matters = useStore(stores.matter, libraryMatters);
  const matterId = useStore(stores.matter, documentMatter);
  const canStartNew = useStore(thread.store, canStartNewThread);
  const currentThreadId = useStore(thread.store, savedThreadId);
  const hasOpenQuestion = useStore(thread.store, isAsking);
  const questionAnnouncement = useQuestionAnnouncement(hasOpenQuestion, threadShown);
  const composer = useRef<ComposerHandle>(null);
  const historyButton = useRef<HTMLButtonElement>(null);
  const settingsButton = useRef<HTMLButtonElement>(null);
  // Focus moves once its target shows (a hidden tab is inert), so after the render that shows it.
  const [focusRequest, setFocusRequest] = useState<{ target: FocusTarget }>();
  useEffect(() => {
    if (focusRequest === undefined) return;
    const targets = { composer: composer.current, history: historyButton.current, settings: settingsButton.current };
    targets[focusRequest.target]?.focus();
  }, [focusRequest]);

  /**
   * Opening History looks up the document's key first: only the latest lookup opens it, and closing the panel (or
   * opening Settings) drops one.
   */
  const historyLookups = useRef(0);
  const closePanel = useCallback((focus?: FocusTarget) => {
    historyLookups.current++;
    setPanel(undefined);
    if (focus !== undefined) setFocusRequest({ target: focus });
  }, []);
  const toggleHistory = () => {
    if (historyShown) {
      closePanel();
      return;
    }
    setTab("threads");
    // Open while another tab showed: Threads shows it as it was.
    if (panel?.name === "history") return;
    const lookup = ++historyLookups.current;
    void thread.store
      .getState()
      .knownDocKey()
      .then((docKey) => {
        if (lookup === historyLookups.current) setPanel({ name: "history", docKey });
      });
  };
  const toggleSettings = () => {
    if (settingsShown) {
      closePanel();
      return;
    }
    setTab("threads");
    // Open while another tab showed: Threads shows it as it was.
    if (panel?.name === "settings") return;
    historyLookups.current++;
    setPanel({ name: "settings" });
  };
  const closeFromHistory = useCallback(() => closePanel("history"), [closePanel]);
  const closeFromSettings = useCallback(() => closePanel("settings"), [closePanel]);
  const openThread = useCallback(
    (saved: SavedThread) => {
      const state = thread.store.getState();
      if (!canStartNewThread(state)) return;
      state.open(saved, stores.agents.getState().agents ?? []);
      closePanel("composer");
    },
    [thread, stores, closePanel],
  );
  // From an agent's Activity: Threads shows the thread, in place of History or Settings if either is open.
  const showThread = useCallback(() => {
    setTab("threads");
    closePanel("composer");
  }, [closePanel]);
  const openFromActivity = useCallback(
    (saved: SavedThread) => {
      if (!canStartNewThread(thread.store.getState())) return;
      setTab("threads");
      openThread(saved);
    },
    [thread, openThread],
  );
  // The open thread is gone: a new one starts, so the next run isn't sent into it.
  const threadDeleted = useCallback(
    (id: string) => {
      const state = thread.store.getState();
      if (state.threadId === id) state.newThread();
    },
    [thread],
  );

  // The service is back (a Retry found it): the thread can ask, and send the statuses it couldn't, again.
  const reconnected = useCallback(() => {
    thread.store.getState().serviceRestored();
    onReconnected();
  }, [thread, onReconnected]);
  // History's and Activity's Retry, once a load found the service gone, reconnect as the thread's Retry does.
  const reconnect = useCallback(async () => {
    await onReconnect?.();
    reconnected();
  }, [onReconnect, reconnected]);

  const startNewThread = useCallback(() => {
    thread.store.getState().newThread();
    closePanel();
  }, [thread, closePanel]);
  const runAgent = useCallback(
    (agent: AgentInfo) => {
      const state = thread.store.getState();
      if (!canStartNewThread(state)) return;
      setTab("threads");
      if (state.runs.length > 0) state.newThread();
      const draft = stores.composer.getState();
      draft.setAgent(agent);
      draft.setText(agent.starterPrompt);
      closePanel("composer");
    },
    [thread, stores, closePanel],
  );
  return (
    <>
      <PaneHeader
        matter={matter}
        historyOpen={historyShown}
        onHistory={toggleHistory}
        historyButton={historyButton}
        showNewThread={tab === "threads"}
        canStartNew={canStartNew}
        onNewThread={startNewThread}
        settingsOpen={settingsShown}
        onSettings={toggleSettings}
        settingsButton={settingsButton}
      />
      <div className={styles.content}>
        <TabPanel tab="threads" selected={tab}>
          <ThreadsTab
            thread={thread}
            stores={stores}
            host={host}
            composer={composer}
            shown={threadShown}
            hidden={panel !== undefined}
            onReconnect={onReconnect}
            onReconnected={reconnected}
          />
          {panel?.name === "history" && (
            <HistoryPanel
              api={api}
              docKey={panel.docKey}
              currentThreadId={currentThreadId}
              canOpen={canStartNew}
              onOpen={openThread}
              onDeleted={threadDeleted}
              onClose={closeFromHistory}
              onReconnect={reconnect}
            />
          )}
          {panel?.name === "settings" && (
            <SettingsPanel api={api} settings={stores.settings} shown={settingsShown} onClose={closeFromSettings} />
          )}
        </TabPanel>
        <TabPanel tab="agents" selected={tab}>
          <AgentsPanel
            stores={stores}
            api={api}
            currentThreadId={currentThreadId}
            shown={tab === "agents"}
            canRun={canStartNew}
            onRun={runAgent}
            onOpenThread={openFromActivity}
            onShowThread={showThread}
            onReconnect={reconnect}
          />
        </TabPanel>
        <TabPanel tab="library" selected={tab}>
          <LibraryTab api={api} composer={stores.composer} matterId={matterId} matters={matters} />
        </TabPanel>
      </div>
      <PaneTabs selected={tab} onSelect={setTab} hasOpenQuestion={hasOpenQuestion} />
      {/* Outside the tab panels, which are hidden from assistive technology while another tab shows. */}
      <div className={styles.visuallyHidden} aria-live="polite" data-testid="question-announcer">
        {questionAnnouncement}
      </div>
    </>
  );
}

const noop = () => undefined;

export function App({ host, api, scenario, onReconnect, storage }: AppProps) {
  const styles = useStyles();
  const stores = usePaneStores(host, api, storage);
  const thread = useThread(host, api, scenario, stores.settings);
  // At mount, and again once a Retry finds the service.
  const reload = useCallback(() => loadCatalogs(stores), [stores]);
  useEffect(reload, [reload]);
  const matters = useStore(stores.matter, (state) => state.matters);
  const matterId = useStore(stores.matter, (state) => state.matterId);
  const saveFailed = useStore(stores.matter, (state) => state.saveFailed);
  const selectMatter = useCallback((id: string | undefined) => void stores.matter.getState().select(id), [stores]);
  const matter = <MatterPicker matters={matters} matterId={matterId} saveFailed={saveFailed} onSelect={selectMatter} />;
  return (
    <main className={styles.root} data-host-mode={host.mode}>
      {thread === undefined ? (
        <PaneHeader
          matter={matter}
          historyOpen={false}
          onHistory={noop}
          showNewThread
          canStartNew={false}
          onNewThread={noop}
          settingsOpen={false}
          onSettings={noop}
        />
      ) : (
        <Pane
          thread={thread}
          stores={stores}
          host={host}
          api={api}
          matter={matter}
          onReconnect={onReconnect}
          onReconnected={reload}
        />
      )}
    </main>
  );
}
