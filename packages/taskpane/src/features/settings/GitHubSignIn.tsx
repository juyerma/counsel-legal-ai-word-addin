import {
  Button,
  makeStyles,
  MessageBar,
  MessageBarActions,
  MessageBarBody,
  Spinner,
  tokens,
} from "@fluentui/react-components";
import type { GitHubAuthStatus } from "@counsel/shared";
import { useCallback, useEffect, useId, useRef, useState } from "react";
import { isConflict, type ApiClient } from "../../api/apiClient";
import { openInBrowser } from "../../platform/browser";
import { copyText } from "../../platform/clipboard";
import { t } from "../../strings/t";

/** How often a pending sign-in asks the service whether GitHub has the lawyer's approval. */
export const SIGN_IN_POLL_MS = 3000;

const useStyles = makeStyles({
  root: { display: "flex", flexDirection: "column", alignItems: "flex-start", gap: "8px" },
  // The code and what to do with it, in a card of its own.
  pending: {
    alignSelf: "stretch",
    display: "flex",
    flexDirection: "column",
    alignItems: "flex-start",
    gap: "8px",
    padding: "12px",
    border: "1px solid var(--c-line)",
    borderRadius: "var(--c-radius-card)",
    backgroundColor: "var(--c-surface)",
  },
  label: { margin: 0, color: "var(--c-muted)", fontSize: "13px", lineHeight: "20px" },
  code: {
    fontFamily: tokens.fontFamilyMonospace,
    fontSize: "24px",
    lineHeight: "32px",
    letterSpacing: "0.08em",
    color: "var(--c-ink)",
    // One click selects all of it, for copying by hand.
    userSelect: "all",
  },
  row: { display: "flex", flexWrap: "wrap", alignItems: "center", columnGap: "8px", rowGap: "4px" },
  codeRow: { display: "flex", flexWrap: "wrap", alignItems: "baseline", columnGap: "12px" },
  copied: { color: "var(--c-muted)", fontSize: "12px", lineHeight: "16px" },
  // A text-like action: its label lines up with the card's content.
  cancel: { minWidth: "auto", marginLeft: "-12px" },
  status: {
    margin: 0,
    color: "var(--c-ink)",
    fontSize: "13px",
    lineHeight: "20px",
    overflowWrap: "anywhere",
    // Focus can land here (it isn't a control) to say how the service signs in.
    outlineStyle: "none",
  },
  notice: { alignSelf: "stretch" },
});

const ERROR_KEYS: Record<NonNullable<GitHubAuthStatus["error"]>, string> = {
  denied: "settings.github.denied",
  expired: "settings.github.expired",
  failed: "settings.github.failed",
};

const FAILED: GitHubAuthStatus = { state: "signed_out", error: "failed" };

/** What the card shows for `status`: a change of view moves focus to the view's main control. */
const viewOf = ({ state, error }: GitHubAuthStatus): string => (error === undefined ? state : `${state}:${error}`);

/** Selects the text of `element`, for the lawyer to copy by hand. */
function selectContents(element: HTMLElement): void {
  const selection = window.getSelection();
  if (selection === null) return;
  const range = document.createRange();
  range.selectNodeContents(element);
  selection.removeAllRanges();
  selection.addRange(range);
}

export type GitHubSignInProps = {
  api: Pick<ApiClient, "getGitHubAuth" | "startGitHubSignIn" | "cancelGitHubSignIn" | "signOutGitHub">;
  /** Signed in or out from here: what Copilot can do changed. */
  onAccountChanged: () => void;
};

/**
 * Signs the Counsel service in to GitHub with the device flow, for Copilot. Signed out, it offers Sign in with
 * GitHub; pending, it shows the one-time code with Copy code and Open GitHub, and asks the service every
 * `SIGN_IN_POLL_MS` whether GitHub has the approval, one request at a time, for as long as it is mounted; signed in, it
 * says as whom, with Sign out. A service that uses its own `GITHUB_TOKEN` can't sign in or out here. A sign-in that
 * couldn't start, was denied or expired says so, with Try again. Until the service says where the sign-in stands, and
 * if it can't, the card shows nothing. When the view changes, focus moves to its main control, unless it is elsewhere
 * in the pane.
 */
export function GitHubSignIn({ api, onAccountChanged }: GitHubSignInProps) {
  const styles = useStyles();
  const statusId = useId();
  /** Undefined until it loads, and when it couldn't. */
  const [status, setStatus] = useState<GitHubAuthStatus>();
  /** A sign-in, cancel or sign-out is in flight. */
  const [busy, setBusy] = useState(false);
  /** Each request the lawyer made: a repeated failure shows (and is announced) again. */
  const [round, setRound] = useState(0);
  /** Copies of this code: each says "Copied" again. */
  const [copies, setCopies] = useState(0);
  /** Polls answered, or failed: each sets the next one. */
  const [polls, setPolls] = useState(0);

  const alive = useRef(false);
  useEffect(() => {
    alive.current = true;
    return () => {
      alive.current = false;
    };
  }, []);
  const accountChanged = useRef(onAccountChanged);
  accountChanged.current = onAccountChanged;

  const card = useRef<HTMLDivElement>(null);
  const code = useRef<HTMLOutputElement>(null);
  const focusTarget = useRef<HTMLElement | null>(null);
  const mainControl = useCallback((element: HTMLElement | null) => {
    focusTarget.current = element;
  }, []);
  const shown = useRef<GitHubAuthStatus>();
  const moveFocus = useRef(false);

  /** Shows `next`; `byLawyer` when it answers what the lawyer asked for. */
  const show = useCallback((next: GitHubAuthStatus, byLawyer = false) => {
    if (!alive.current) return;
    const previous = shown.current;
    shown.current = next;
    if (previous !== undefined) {
      if (byLawyer || viewOf(previous) !== viewOf(next)) moveFocus.current = true;
      if ((previous.state === "signed_in") !== (next.state === "signed_in")) accountChanged.current();
    }
    if (byLawyer) setRound((n) => n + 1);
    setStatus(next);
  }, []);

  useEffect(() => {
    if (!moveFocus.current) return;
    moveFocus.current = false;
    const active = document.activeElement;
    // Only when focus was in the card, or went away with what it was on.
    if (active === null || active === document.body || card.current?.contains(active)) focusTarget.current?.focus();
  }, [status, round]);

  useEffect(() => {
    let live = true;
    api.getGitHubAuth().then(
      (loaded) => {
        if (live) show(loaded);
      },
      () => {
        // Nothing to show: opening Settings again asks again.
      },
    );
    return () => {
      live = false;
    };
  }, [api, show]);

  // The next poll is set once the last one has answered, so only one is ever in flight.
  const pending = status?.state === "pending";
  useEffect(() => {
    if (!pending) return;
    let live = true;
    const timer = setTimeout(() => {
      const answered = () => {
        if (live) setPolls((n) => n + 1);
      };
      api.getGitHubAuth().then((next) => {
        if (live) show(next);
        answered();
      }, answered);
    }, SIGN_IN_POLL_MS);
    return () => {
      live = false;
      clearTimeout(timer);
    };
  }, [api, show, pending, polls]);

  /** Sends what the lawyer asked for; `fallback` is what shows if it fails, or undefined to keep what shows. */
  const request = async (
    send: () => Promise<GitHubAuthStatus>,
    fallback: (error: unknown) => Promise<GitHubAuthStatus | undefined>,
  ) => {
    setBusy(true);
    let next: GitHubAuthStatus | undefined;
    try {
      next = await send();
    } catch (error) {
      next = await fallback(error);
    }
    if (!alive.current) return;
    setBusy(false);
    if (next !== undefined) show(next, true);
  };

  const signIn = () => {
    setCopies(0);
    void request(
      () => api.startGitHubSignIn(),
      // Refused: signed in meanwhile, or the service uses its own token; it shows which.
      async (error) => (isConflict(error) ? api.getGitHubAuth().catch(() => FAILED) : FAILED),
    );
  };
  // When cancelling or signing out fails, the sign-in is still as it showed.
  const cancel = () => void request(() => api.cancelGitHubSignIn(), () => Promise.resolve(undefined));
  const signOut = () => void request(() => api.signOutGitHub(), () => Promise.resolve(undefined));

  const copy = async () => {
    const userCode = status?.userCode;
    if (userCode === undefined) return;
    try {
      await copyText(userCode);
      if (alive.current) setCopies((n) => n + 1);
    } catch {
      // Some Office webviews refuse the clipboard: the code is selected, to copy by hand.
      if (code.current !== null) selectContents(code.current);
    }
  };
  const openGitHub = () => {
    if (status?.verificationUri !== undefined) openInBrowser(status.verificationUri);
  };

  if (status === undefined) return null;
  return (
    <div ref={card} className={styles.root}>
      {status.state === "env" && (
        <p ref={mainControl} className={styles.status} tabIndex={-1}>
          {t("settings.github.env")}
        </p>
      )}
      {status.state === "signed_in" && (
        <>
          <div className={styles.row}>
            <p id={statusId} className={styles.status}>
              {status.login === undefined
                ? t("settings.github.signedInNoLogin")
                : t("settings.github.signedIn", { login: status.login })}
            </p>
            <Button ref={mainControl} aria-describedby={statusId} disabledFocusable={busy} onClick={signOut}>
              {t("settings.github.signOut")}
            </Button>
          </div>
          {status.saved === false && (
            <MessageBar className={styles.notice} intent="warning" layout="multiline">
              <MessageBarBody>{t("settings.github.notSaved")}</MessageBarBody>
            </MessageBar>
          )}
        </>
      )}
      {status.state === "pending" && (
        <div className={styles.pending}>
          <p className={styles.label}>{t("settings.github.enterCode")}</p>
          <div className={styles.codeRow}>
            <output ref={code} className={styles.code} aria-label={t("settings.github.code")}>
              {status.userCode}
            </output>
            <span className={styles.copied} aria-live="polite">
              {copies > 0 && <span key={copies}>{t("settings.github.copied")}</span>}
            </span>
          </div>
          <div className={styles.row}>
            <Button ref={mainControl} onClick={() => void copy()}>
              {t("settings.github.copy")}
            </Button>
            <Button appearance="primary" onClick={openGitHub}>
              {t("settings.github.open")}
            </Button>
          </div>
          <Spinner size="extra-tiny" label={t("settings.github.waiting")} />
          <Button className={styles.cancel} appearance="subtle" disabledFocusable={busy} onClick={cancel}>
            {t("settings.github.cancel")}
          </Button>
        </div>
      )}
      {status.state === "signed_out" &&
        (status.error === undefined ? (
          <Button ref={mainControl} appearance="primary" disabledFocusable={busy} onClick={signIn}>
            {t("settings.github.signIn")}
          </Button>
        ) : (
          <MessageBar
            key={round}
            className={styles.notice}
            intent={status.error === "failed" ? "error" : "warning"}
            layout="multiline"
          >
            <MessageBarBody>{t(ERROR_KEYS[status.error])}</MessageBarBody>
            <MessageBarActions>
              <Button ref={mainControl} disabledFocusable={busy} onClick={signIn}>
                {t("settings.github.tryAgain")}
              </Button>
            </MessageBarActions>
          </MessageBar>
        ))}
    </div>
  );
}
