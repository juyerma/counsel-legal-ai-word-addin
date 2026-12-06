import { makeStyles, tokens } from "@fluentui/react-components";
import { useCallback, useEffect, useState, useSyncExternalStore } from "react";
import type { ApiClient } from "../api/apiClient";
import type { HostContext } from "../boot/boot";
import { AskPanel } from "../features/ask/AskPanel";
import { createRunStore, type RunState, type RunStore } from "../run/runStore";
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

/**
 * One run store per mount. It is created in the effect so that a remount (Strict Mode, Fast Refresh) gets a
 * fresh store rather than one its own cleanup disposed. Unmounting stops an active run.
 */
function useRunStore(host: HostContext, api: ApiClient, scenario: string | undefined): RunStore | undefined {
  const [store, setStore] = useState<RunStore>();
  useEffect(() => {
    const created = createRunStore({ api, host, scenario });
    setStore(created);
    return () => {
      const state = created.getState();
      if (state.status === "starting" || state.status === "streaming") void state.cancel();
      state.dispose();
    };
  }, [host, api, scenario]);
  return store;
}

function useServiceLost(store: RunStore | undefined, onServiceLost: (() => void) | undefined) {
  useEffect(() => {
    if (store === undefined || onServiceLost === undefined) return;
    const check = (state: RunState) => {
      if (state.serviceLost) onServiceLost();
    };
    check(store.getState());
    return store.subscribe(check);
  }, [store, onServiceLost]);
}

/** Whether a run is starting or streaming; false before the store exists. */
function useRunActive(store: RunStore | undefined): boolean {
  const subscribe = useCallback((onChange: () => void) => store?.subscribe(onChange) ?? (() => undefined), [store]);
  return useSyncExternalStore(subscribe, () => {
    const status = store?.getState().status;
    return status === "starting" || status === "streaming";
  });
}

// The pane holds a single run until threads exist, so New thread has nothing to start yet.
const startNewThread = () => undefined;

export function App({ host, api, scenario, onServiceLost }: AppProps) {
  const styles = useStyles();
  const store = useRunStore(host, api, scenario);
  useServiceLost(store, onServiceLost);
  const runActive = useRunActive(store);
  return (
    <main className={styles.root} data-host-mode={host.mode}>
      <PaneHeader canStartNew={store !== undefined && !runActive} onNewThread={startNewThread} />
      {store !== undefined && <AskPanel store={store} doc={host.document} />}
    </main>
  );
}
