import { makeStyles, tokens } from "@fluentui/react-components";
import { useEffect, useState } from "react";
import type { ApiClient } from "../api/apiClient";
import type { HostContext } from "../boot/boot";
import { AskPanel } from "../features/ask/AskPanel";
import { createRunStore, type RunState, type RunStore } from "../run/runStore";
import { createServedTextRegister, type ServedTextRegister } from "../run/servedTexts";
import { Header } from "./Header";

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

type Run = { store: RunStore; served: ServedTextRegister };

/**
 * One run store per mount. It is created in the effect so that a remount (Strict Mode, Fast Refresh) gets a
 * fresh store rather than one its own cleanup disposed. Unmounting stops an active run.
 */
function useRunStore(host: HostContext, api: ApiClient, scenario: string | undefined): Run | undefined {
  const [run, setRun] = useState<Run>();
  useEffect(() => {
    const served = createServedTextRegister();
    const store = createRunStore({ api, host, served, scenario });
    setRun({ store, served });
    return () => {
      const state = store.getState();
      if (state.status === "starting" || state.status === "streaming") void state.cancel();
      state.dispose();
    };
  }, [host, api, scenario]);
  return run;
}

function useServiceLost(run: Run | undefined, onServiceLost: (() => void) | undefined) {
  useEffect(() => {
    if (run === undefined || onServiceLost === undefined) return;
    const check = (state: RunState) => {
      if (state.serviceLost) onServiceLost();
    };
    check(run.store.getState());
    return run.store.subscribe(check);
  }, [run, onServiceLost]);
}

export function App({ host, api, scenario, onServiceLost }: AppProps) {
  const styles = useStyles();
  const run = useRunStore(host, api, scenario);
  useServiceLost(run, onServiceLost);
  return (
    <main className={styles.root} data-host-mode={host.mode}>
      <Header caps={host.caps} api={api} />
      {run !== undefined && <AskPanel store={run.store} served={run.served} doc={host.document} />}
    </main>
  );
}
