import { Button, makeStyles, MessageBar, MessageBarActions, MessageBarBody, tokens } from "@fluentui/react-components";
import type { QuestionAnswer } from "@counsel/shared";
import { useCallback, useEffect, useRef, useState, type ReactNode } from "react";
import { useStore, type StoreApi } from "zustand";
import { createAgentsStore, type AgentsState } from "../agents/agentsStore";
import type { ApiClient } from "../api/apiClient";
import type { HostContext } from "../boot/boot";
import { createComposerStore, type ComposerState } from "../composer/composerStore";
import { Composer, type ComposerHandle, type ComposerInput } from "../features/composer/Composer";
import { QuestionCard } from "../features/questions/QuestionCard";
import { ThreadView } from "../features/thread/ThreadView";
import { createLibraryStore, type LibraryState } from "../library/libraryStore";
import { createMatterStore, type MatterState } from "../matter/matterStore";
import { createLocalStore, type KeyValueStore } from "../platform/storage";
import { t } from "../strings/t";
import { createSuggestionActions, type SuggestionActions } from "../thread/suggestionActions";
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
  // The thread scrolls edge to edge, so its scrollbar sits at the pane's edge.
  thread: { display: "flex", flexDirection: "column", flexGrow: 1, minHeight: 0, margin: "0 -12px" },
  pageTitle: {
    margin: "4px 0 0",
    fontFamily: "var(--c-serif)",
    fontSize: "22px",
    fontWeight: tokens.fontWeightRegular,
    lineHeight: "28px",
    color: "var(--c-ink)",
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
  /** Keeps the lawyer's starred agents and agent usage; the page's local storage by default. */
  storage?: KeyValueStore;
};

type Thread = { store: StoreApi<ThreadState>; actions: SuggestionActions };

/**
 * One thread store, with its suggestion actions, per mount. They are created in the effect so that a remount
 * (Strict Mode, Fast Refresh) gets fresh ones rather than ones its own cleanup disposed. Unmounting stops an active
 * run.
 */
function useThread(host: HostContext, api: ApiClient, scenario: string | undefined): Thread | undefined {
  const [thread, setThread] = useState<Thread>();
  useEffect(() => {
    const store = createThreadStore({ api, host, scenario });
    const actions = createSuggestionActions({ store, host });
    setThread({ store, actions });
    return () => {
      const state = store.getState();
      if (state.active) void state.cancel();
      state.dispose();
      actions.dispose();
    };
  }, [host, api, scenario]);
  return thread;
}

/** The pane's other stores. Unlike the thread they hold nothing to stop or dispose, so one set lasts the mount. */
type PaneStores = {
  agents: StoreApi<AgentsState>;
  composer: StoreApi<ComposerState>;
  matter: StoreApi<MatterState>;
  library: StoreApi<LibraryState>;
};

function usePaneStores(host: HostContext, api: ApiClient, storage: KeyValueStore | undefined): PaneStores {
  const [stores] = useState(() => ({
    agents: createAgentsStore({ api, store: storage ?? createLocalStore() }),
    composer: createComposerStore(),
    matter: createMatterStore({ api, settings: host.settings }),
    library: createLibraryStore({ api }),
  }));
  return stores;
}

/** Loads what the pane lists from the service: the agent catalog, the matters and the Library's documents. */
function loadCatalogs(stores: PaneStores): void {
  void stores.agents.getState().load();
  void stores.matter.getState().load();
  void stores.library.getState().load();
}

const catalog = (state: AgentsState) => state.agents;
const libraryDocs = (state: LibraryState) => state.docs;
const documentMatter = (state: MatterState) => state.matterId;
const isActive = (state: ThreadState) => state.active;
const isServiceLost = (state: ThreadState) => state.serviceLost;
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
  /** The Threads tab is the one shown. */
  shown: boolean;
  onReconnect: (() => Promise<void>) | undefined;
  /** A Retry found the service again. */
  onReconnected: () => void;
};

/**
 * The thread, and the composer docked under it. While the service is lost, a banner with Retry sits above the
 * composer and nothing can be sent; everything that only touches the document (apply, discard, show, copy, Reject this
 * run) keeps working. While the run waits for answers, the question card sits above the composer. Once a run starts,
 * the composer empties and the run counts toward its agent's usage.
 */
function ThreadsTab({ thread, stores, host, shown, onReconnect, onReconnected }: ThreadsTabProps) {
  const styles = useStyles();
  const { store, actions } = thread;
  const active = useStore(store, isActive);
  const serviceLost = useStore(store, isServiceLost);
  const asking = useStore(store, askingRun);
  const agents = useStore(stores.agents, catalog);
  const docs = useStore(stores.library, libraryDocs);
  const matterId = useStore(stores.matter, documentMatter);
  const [reconnecting, setReconnecting] = useState(false);
  const composer = useRef<ComposerHandle>(null);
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
    [stores],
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
    store.getState().serviceRestored();
    onReconnected();
  };

  return (
    <>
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
      {/* Hidden with its tab, the composer leaves Esc to the tab that is shown. */}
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
    </>
  );
}

type PaneProps = {
  thread: Thread;
  stores: PaneStores;
  host: HostContext;
  /** The header's matter picker. */
  matter: ReactNode;
  onReconnect: (() => Promise<void>) | undefined;
  onReconnected: () => void;
};

/** The header, the content of the tab chosen, and the tab bar. Every tab keeps its content while another is shown. */
function Pane({ thread, stores, host, matter, onReconnect, onReconnected }: PaneProps) {
  const styles = useStyles();
  const [tab, setTab] = useState<PaneTab>("threads");
  const canStartNew = useStore(thread.store, canStartNewThread);
  const hasOpenQuestion = useStore(thread.store, isAsking);
  const startNewThread = useCallback(() => thread.store.getState().newThread(), [thread]);
  return (
    <>
      <PaneHeader
        matter={matter}
        showNewThread={tab === "threads"}
        canStartNew={canStartNew}
        onNewThread={startNewThread}
      />
      <div className={styles.content}>
        <TabPanel tab="threads" selected={tab}>
          <ThreadsTab
            thread={thread}
            stores={stores}
            host={host}
            shown={tab === "threads"}
            onReconnect={onReconnect}
            onReconnected={onReconnected}
          />
        </TabPanel>
        <TabPanel tab="agents" selected={tab}>
          <h2 className={styles.pageTitle}>{t("tabs.agents")}</h2>
        </TabPanel>
        <TabPanel tab="library" selected={tab}>
          <h2 className={styles.pageTitle}>{t("tabs.library")}</h2>
        </TabPanel>
      </div>
      <PaneTabs selected={tab} onSelect={setTab} hasOpenQuestion={hasOpenQuestion} />
    </>
  );
}

const noop = () => undefined;

export function App({ host, api, scenario, onReconnect, storage }: AppProps) {
  const styles = useStyles();
  const thread = useThread(host, api, scenario);
  const stores = usePaneStores(host, api, storage);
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
        <PaneHeader matter={matter} showNewThread canStartNew={false} onNewThread={noop} />
      ) : (
        <Pane
          thread={thread}
          stores={stores}
          host={host}
          matter={matter}
          onReconnect={onReconnect}
          onReconnected={reload}
        />
      )}
    </main>
  );
}
