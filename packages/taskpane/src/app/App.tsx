import { Button, makeStyles, MessageBar, MessageBarActions, MessageBarBody } from "@fluentui/react-components";
import type { AgentInfo, QuestionAnswer } from "@counsel/shared";
import { useCallback, useEffect, useRef, useState } from "react";
import { useStore, type StoreApi } from "zustand";
import type { ApiClient } from "../api/apiClient";
import type { HostContext } from "../boot/boot";
import { Composer, type ComposerHandle, type ComposerInput } from "../features/composer/Composer";
import { QuestionCard } from "../features/questions/QuestionCard";
import { ThreadView } from "../features/thread/ThreadView";
import { t } from "../strings/t";
import { createSuggestionActions, type SuggestionActions } from "../thread/suggestionActions";
import {
  canStartNewThread,
  createThreadStore,
  openQuestions,
  type ThreadRun,
  type ThreadState,
} from "../thread/threadStore";
import { PaneHeader } from "./PaneHeader";

const useStyles = makeStyles({
  root: {
    display: "flex",
    flexDirection: "column",
    gap: "8px",
    height: "100vh",
    padding: "10px 12px 12px",
    boxSizing: "border-box",
  },
  // The thread scrolls edge to edge, so its scrollbar sits at the pane's edge.
  thread: { display: "flex", flexDirection: "column", flexGrow: 1, minHeight: 0, margin: "0 -12px" },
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

const NO_AGENTS: readonly AgentInfo[] = [];

/** How long the composer waits for the agent catalog before it lets the lawyer type without it. */
export const AGENTS_WAIT_MS = 2000;

/**
 * The service's agent catalog: undefined while it loads, for at most `AGENTS_WAIT_MS`; empty if it can't load
 * (asking without an agent still works). A catalog that arrives late still replaces the empty one. A new
 * `connection` (after a reconnect) loads it again, keeping the current one meanwhile.
 */
function useAgents(api: ApiClient, connection: number): readonly AgentInfo[] | undefined {
  const [agents, setAgents] = useState<readonly AgentInfo[]>();
  useEffect(() => {
    let live = true;
    const giveUp = () => {
      if (live) setAgents((current) => current ?? NO_AGENTS);
    };
    const timer = setTimeout(giveUp, AGENTS_WAIT_MS);
    void api
      .getAgents()
      .then((response) => {
        if (live) setAgents(response.agents);
      }, giveUp)
      .finally(() => clearTimeout(timer));
    return () => {
      live = false;
      clearTimeout(timer);
    };
  }, [api, connection]);
  return agents;
}

const firstPrompt = (state: ThreadState) => state.runs[0]?.prompt;
const isActive = (state: ThreadState) => state.active;
const isServiceLost = (state: ThreadState) => state.serviceLost;
/** The last run while it streams and waits for the lawyer to answer a question. */
const askingRun = (state: ThreadState): ThreadRun | undefined => {
  const run = state.runs.at(-1);
  return run?.status === "streaming" && openQuestions(run).length > 0 ? run : undefined;
};

type ThreadPaneProps = {
  thread: Thread;
  host: HostContext;
  api: ApiClient;
  onReconnect: (() => Promise<void>) | undefined;
};

/**
 * The header titled after the thread, the thread, and the composer docked under it. While the service is lost, a
 * banner with Retry sits above the composer and nothing can be sent; everything that only touches the document
 * (apply, discard, show, copy, Reject this run) keeps working. While the run waits for answers, the question card sits
 * above the composer.
 */
function ThreadPane({ thread, host, api, onReconnect }: ThreadPaneProps) {
  const styles = useStyles();
  const { store, actions } = thread;
  const title = useStore(store, firstPrompt);
  const canStartNew = useStore(store, canStartNewThread);
  const active = useStore(store, isActive);
  const serviceLost = useStore(store, isServiceLost);
  const asking = useStore(store, askingRun);
  const [connection, setConnection] = useState(0);
  const agents = useAgents(api, connection);
  const [reconnecting, setReconnecting] = useState(false);
  const composer = useRef<ComposerHandle>(null);
  const retryButton = useRef<HTMLButtonElement>(null);

  const send = useCallback(
    (input: ComposerInput) => {
      const state = store.getState();
      if (!state.active && !state.serviceLost) void state.send(input);
    },
    [store],
  );
  const stop = useCallback(() => void store.getState().cancel(), [store]);
  const startNewThread = useCallback(() => store.getState().newThread(), [store]);
  const fillComposer = useCallback((prompt: string) => composer.current?.fill(prompt), []);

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
    setConnection((n) => n + 1);
  };

  return (
    <>
      <PaneHeader title={title} canStartNew={canStartNew} onNewThread={startNewThread} />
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
      <Composer
        ref={composer}
        agents={agents}
        active={active}
        canSend={!serviceLost}
        onSend={send}
        onStop={stop}
      />
    </>
  );
}

const noop = () => undefined;

export function App({ host, api, scenario, onReconnect }: AppProps) {
  const styles = useStyles();
  const thread = useThread(host, api, scenario);
  return (
    <main className={styles.root} data-host-mode={host.mode}>
      {thread === undefined ? (
        <PaneHeader canStartNew={false} onNewThread={noop} />
      ) : (
        <ThreadPane thread={thread} host={host} api={api} onReconnect={onReconnect} />
      )}
    </main>
  );
}
