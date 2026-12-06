import { makeStyles, tokens } from "@fluentui/react-components";
import { useCallback, useEffect, useState, useSyncExternalStore } from "react";
import type { StoreApi } from "zustand";
import type { ApiClient } from "../api/apiClient";
import type { HostContext } from "../boot/boot";
import { AskPanel } from "../features/ask/AskPanel";
import { createSuggestionActions, type SuggestionActions } from "../thread/suggestionActions";
import { createThreadStore, type ThreadState } from "../thread/threadStore";
import { PaneHeader } from "./PaneHeader";

const useStyles = makeStyles({
  root: {
    display: "flex",
    flexDirection: "column",
    gap: tokens.spacingVerticalM,
    padding: tokens.spacingHorizontalM,
  },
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

/** Whether a run is starting or streaming; false before the store exists. */
function useRunActive(store: StoreApi<ThreadState> | undefined): boolean {
  const subscribe = useCallback((onChange: () => void) => store?.subscribe(onChange) ?? (() => undefined), [store]);
  return useSyncExternalStore(subscribe, () => store?.getState().active ?? false);
}

export function App({ host, api, scenario, onServiceLost }: AppProps) {
  const styles = useStyles();
  const thread = useThread(host, api, scenario);
  const store = thread?.store;
  useServiceLost(store, onServiceLost);
  const runActive = useRunActive(store);
  const startNewThread = useCallback(() => store?.getState().newThread(), [store]);
  return (
    <main className={styles.root} data-host-mode={host.mode}>
      <PaneHeader canStartNew={store !== undefined && !runActive} onNewThread={startNewThread} />
      {store !== undefined && <AskPanel store={store} doc={host.document} />}
    </main>
  );
}
