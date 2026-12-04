import { makeStyles, tokens } from "@fluentui/react-components";
import { useEffect, useState } from "react";
import type { ApiClient } from "../api/apiClient";
import type { HostContext } from "../boot/boot";
import { AskPanel } from "../features/ask/AskPanel";
import { createRunStore, type RunStore } from "../run/runStore";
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

export function App({ host, api, scenario }: AppProps) {
  const styles = useStyles();
  const run = useRunStore(host, api, scenario);
  return (
    <main className={styles.root} data-host-mode={host.mode}>
      <Header caps={host.caps} api={api} />
      {run !== undefined && <AskPanel store={run.store} served={run.served} doc={host.document} />}
    </main>
  );
}
