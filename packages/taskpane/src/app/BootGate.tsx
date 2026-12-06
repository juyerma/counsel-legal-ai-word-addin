import { Button, MessageBar, MessageBarActions, MessageBarBody, Spinner } from "@fluentui/react-components";
import { CounselError } from "@counsel/office-gateway";
import { useEffect, useRef, useState } from "react";
import { createApiClient, createSwitchableApiClient, type ApiClient } from "../api/apiClient";
import { isOfficeNotLoaded, type HostContext, type ServiceConfig } from "../boot/boot";
import { t } from "../strings/t";
import { ThemeRoot } from "../theme/ThemeRoot";
import { App } from "./App";

export type BootGateProps = {
  /** Boots the host once; Retry (here, or in the pane once the service is lost) only reloads the service config. */
  boot: () => Promise<HostContext>;
  loadConfig: () => Promise<ServiceConfig>;
  /** Mock runner scenario (`?scenario=`); passed on only when the host booted in fake mode. */
  scenario?: string;
  /** Reloads the pane, which is how Retry loads Office.js again; defaults to `location.reload()`. */
  reload?: () => void;
};

type BootState =
  | { status: "booting"; host?: HostContext }
  | { status: "blocked"; host?: HostContext; messageKey: string; retry: boolean; reload?: boolean }
  | { status: "ready"; host: HostContext; api: ApiClient; reconnect: () => Promise<void> };

/** Why this host can't run Counsel, if it can't. word.html serves Word only; Outlook gets its own page. */
function hostBlocker(host: HostContext): string | undefined {
  if (host.caps.host !== "word") return "boot.unsupportedHost";
  if (!host.caps.minimumMet) return "boot.updateOffice";
  return undefined;
}

const reloadWindow = () => window.location.reload();

const connect = (config: ServiceConfig) => createApiClient({ baseUrl: config.apiBase, token: config.devToken });

export function BootGate({ boot, loadConfig, scenario, reload = reloadWindow }: BootGateProps) {
  const [state, setState] = useState<BootState>({ status: "booting" });
  const [attempt, setAttempt] = useState(0);
  const hostPromise = useRef<Promise<HostContext> | null>(null);

  useEffect(() => {
    let active = true;
    const update = (next: BootState) => {
      if (active) setState(next);
    };
    void (async () => {
      let host: HostContext | undefined;
      try {
        hostPromise.current ??= boot();
        host = await hostPromise.current;
        const blocker = hostBlocker(host);
        if (blocker) {
          update({ status: "blocked", host, messageKey: blocker, retry: false });
          return;
        }
        const api = createSwitchableApiClient(connect(await loadConfig()));
        // If the service is lost later (it stopped, or restarted with a new token), the pane's Retry points this same
        // client at a fresh config, so the thread keeps its runs and the records Reject this run needs.
        const reconnect = async () => api.use(connect(await loadConfig()));
        update({ status: "ready", host, api, reconnect });
      } catch (error) {
        // A failed host boot is retried from scratch; a failed config load reuses the booted host.
        if (host === undefined) hostPromise.current = null;
        const fallback = host === undefined ? "office.generic" : "boot.serviceUnavailable";
        const messageKey = error instanceof CounselError ? error.userMessageKey : fallback;
        update({ status: "blocked", host, messageKey, retry: true, reload: isOfficeNotLoaded(error) });
      }
    })();
    return () => {
      active = false;
    };
  }, [boot, loadConfig, attempt]);

  const retry = () => {
    if (state.status === "blocked" && state.reload === true) {
      reload();
      return;
    }
    setState((s) => ({ status: "booting", host: s.host }));
    setAttempt((n) => n + 1);
  };

  return (
    <ThemeRoot theme={state.host?.theme ?? "light"}>
      {state.status === "ready" ? (
        <App
          host={state.host}
          api={state.api}
          scenario={state.host.mode === "fake" ? scenario : undefined}
          onReconnect={state.reconnect}
        />
      ) : state.status === "blocked" ? (
        <MessageBar intent={state.retry ? "error" : "warning"} layout="multiline">
          <MessageBarBody>{t(state.messageKey)}</MessageBarBody>
          {state.retry && (
            <MessageBarActions>
              <Button onClick={retry}>{t("boot.retry")}</Button>
            </MessageBarActions>
          )}
        </MessageBar>
      ) : (
        <Spinner label={t("boot.loading")} />
      )}
    </ThemeRoot>
  );
}
