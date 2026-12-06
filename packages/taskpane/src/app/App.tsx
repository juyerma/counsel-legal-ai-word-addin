import { makeStyles } from "@fluentui/react-components";
import type { AgentInfo } from "@counsel/shared";
import { useCallback, useEffect, useRef, useState } from "react";
import { useStore, type StoreApi } from "zustand";
import type { ApiClient } from "../api/apiClient";
import type { HostContext } from "../boot/boot";
import { Composer, type ComposerHandle, type ComposerInput } from "../features/composer/Composer";
import { ThreadView } from "../features/thread/ThreadView";
import { createSuggestionActions, type SuggestionActions } from "../thread/suggestionActions";
import { canStartNewThread, createThreadStore, type ThreadState } from "../thread/threadStore";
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
  api: ApiClient;
  /** Mock runner scenario for every run (dev and e2e only). */
  scenario?: string;
  /** A run found the Counsel service gone (unreachable, or it rejects the token): the pane needs a new config. */
  onServiceLost?: () => void;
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

function useServiceLost(store: StoreApi<ThreadState> | undefined, onServiceLost: (() => void) | undefined) {
  useEffect(() => {
    if (store === undefined || onServiceLost === undefined) return;
    const check = (state: ThreadState) => {
      if (state.serviceLost) onServiceLost();
    };
    check(store.getState());
    return store.subscribe(check);
  }, [store, onServiceLost]);
}

const NO_AGENTS: readonly AgentInfo[] = [];

/** How long the composer waits for the agent catalog before it lets the lawyer type without it. */
export const AGENTS_WAIT_MS = 2000;

/**
 * The service's agent catalog: undefined while it loads, for at most `AGENTS_WAIT_MS`; empty if it can't load
 * (asking without an agent still works). A catalog that arrives late still replaces the empty one.
 */
function useAgents(api: ApiClient): readonly AgentInfo[] | undefined {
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
  }, [api]);
  return agents;
}

const firstPrompt = (state: ThreadState) => state.runs[0]?.prompt;
const isActive = (state: ThreadState) => state.active;

/** The header titled after the thread, the thread, and the composer docked under it. */
function ThreadPane({ thread, host, api }: { thread: Thread; host: HostContext; api: ApiClient }) {
  const styles = useStyles();
  const { store, actions } = thread;
  const title = useStore(store, firstPrompt);
  const canStartNew = useStore(store, canStartNewThread);
  const active = useStore(store, isActive);
  const agents = useAgents(api);
  const composer = useRef<ComposerHandle>(null);

  const send = useCallback(
    (input: ComposerInput) => {
      const state = store.getState();
      if (!state.active) void state.send(input);
    },
    [store],
  );
  const stop = useCallback(() => void store.getState().cancel(), [store]);
  const startNewThread = useCallback(() => store.getState().newThread(), [store]);
  const fillComposer = useCallback((prompt: string) => composer.current?.fill(prompt), []);

  return (
    <>
      <PaneHeader title={title} canStartNew={canStartNew} onNewThread={startNewThread} />
      <div className={styles.thread}>
        <ThreadView store={store} actions={actions} doc={host.document} onPickPrompt={fillComposer} />
      </div>
      <Composer ref={composer} agents={agents} active={active} onSend={send} onStop={stop} />
    </>
  );
}

const noop = () => undefined;

export function App({ host, api, scenario, onServiceLost }: AppProps) {
  const styles = useStyles();
  const thread = useThread(host, api, scenario);
  useServiceLost(thread?.store, onServiceLost);
  return (
    <main className={styles.root} data-host-mode={host.mode}>
      {thread === undefined ? (
        <PaneHeader canStartNew={false} onNewThread={noop} />
      ) : (
        <ThreadPane thread={thread} host={host} api={api} />
      )}
    </main>
  );
}
