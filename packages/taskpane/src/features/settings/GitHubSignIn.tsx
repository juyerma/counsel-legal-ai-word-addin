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

const ERROR_KEYS: Record<NonNullable<GitHubAuthStatus["error"]>, string> = {
  denied: "settings.github.denied",
  expired: "settings.github.expired",
  failed: "settings.github.failed",
};

const FAILED: GitHubAuthStatus = { state: "signed_out", error: "failed" };

type RequestedAction = "signIn" | "cancel" | "signOut";
/** A request whose failure leaves the sign-in as it was. */
type FailedAction = Exclude<RequestedAction, "signIn">;

const FAILURE_KEYS: Record<FailedAction, string> = {
  cancel: "settings.github.failed",
  signOut: "settings.github.signOutFailed",
};

/** What a newly shown `status` has to tell the lawyer: what went wrong, or that the sign-in wasn't saved. */
function newsOf({ state, error, saved }: GitHubAuthStatus): string | undefined {
  if (error !== undefined) return t(ERROR_KEYS[error]);
  if (state === "signed_in" && saved === false) return t("settings.github.notSaved");
  return undefined;
}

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
  /** Settings shows on screen: a pending sign-in is checked only then. */
  shown: boolean;
  /** Signed in or out from here: what Copilot can do changed. */
  onAccountChanged: () => void;
};

/** What the card's live region says; `seq` makes a repeated text a new announcement. */
type Announcement = { text: string; seq: number };

/**
 * Signs the Counsel service in to GitHub with the device flow, for Copilot. Signed out, it offers Sign in with
 * GitHub; pending, it shows the one-time code with Copy code and Open GitHub, and asks the service every
 * `SIGN_IN_POLL_MS` whether GitHub has the approval, one request at a time, while Settings is `shown` (at once when it
 * shows again); signed in, it says as whom, with Sign out. A service that uses its own `GITHUB_TOKEN` can't sign in or
 * out here, and says so, and whether GitHub refused that token. A sign-in that couldn't start, was denied or expired
 * says so, with Try again; so does a Cancel or Sign out that failed. Until the service says where the sign-in stands,
 * and if it can't, the card shows nothing. When the view changes, focus moves to its main control, unless it is
 * elsewhere in the pane; what went wrong, and a sign-in that couldn't be saved, are said in the card's live region.
 */
export function GitHubSignIn({ api, shown, onAccountChanged }: GitHubSignInProps) {
  const styles = useStyles();
  const statusId = useId();
  const noticeId = useId();
  const failureId = useId();
  /** Undefined until it loads, and when it couldn't. */
  const [status, setStatus] = useState<GitHubAuthStatus>();
  /** A sign-in, cancel or sign-out is in flight. */
  const [busy, setBusy] = useState(false);
  /** The lawyer's last Cancel or Sign out failed, until the next request or the view changes. */
  const [failure, setFailure] = useState<FailedAction>();
  /** Each answer to the lawyer's request: a repeated failure shows again. */
  const [round, setRound] = useState(0);
  /** Copies of this code. */
  const [copies, setCopies] = useState(0);
  /** Polls answered, or failed: each sets the next one. */
  const [polls, setPolls] = useState(0);
  const [announcement, setAnnouncement] = useState<Announcement>();
  const say = useCallback((text: string) => setAnnouncement((a) => ({ text, seq: (a?.seq ?? 0) + 1 })), []);

  const alive = useRef(false);
  useEffect(() => {
    alive.current = true;
    return () => {
      alive.current = false;
    };
  }, []);
  const accountChanged = useRef(onAccountChanged);
  accountChanged.current = onAccountChanged;
  const showing = useRef(shown);
  showing.current = shown;

  const card = useRef<HTMLDivElement>(null);
  const code = useRef<HTMLOutputElement>(null);
  const focusTarget = useRef<HTMLElement | null>(null);
  const mainControl = useCallback((element: HTMLElement | null) => {
    focusTarget.current = element;
  }, []);
  const shownStatus = useRef<GitHubAuthStatus>();
  const moveFocus = useRef(false);
  /** Changes as the lawyer's requests start and end: a poll sent before then answers too late to show. */
  const generation = useRef(0);
  const polling = useRef(false);
  /** A pending sign-in went unchecked while Settings was hidden: check it as soon as it shows. */
  const resume = useRef(false);

  /** Shows `next`; `byLawyer` when it answers what the lawyer asked for. */
  const show = useCallback(
    (next: GitHubAuthStatus, byLawyer = false) => {
      if (!alive.current) return;
      const previous = shownStatus.current;
      shownStatus.current = next;
      if (previous !== undefined) {
        const changed = viewOf(previous) !== viewOf(next);
        if (byLawyer || changed) moveFocus.current = true;
        if (changed) setFailure(undefined);
        if ((previous.state === "signed_in") !== (next.state === "signed_in")) accountChanged.current();
        const news = newsOf(next);
        if (news !== undefined && (byLawyer || changed)) say(news);
      }
      if (byLawyer) setRound((n) => n + 1);
      setStatus(next);
    },
    [say],
  );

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
    if (!shown) {
      resume.current = true;
      return;
    }
    if (polling.current) return;
    const timer = setTimeout(
      () => {
        resume.current = false;
        polling.current = true;
        const sent = generation.current;
        const answered = (next?: GitHubAuthStatus) => {
          polling.current = false;
          if (!alive.current) return;
          // Hidden meanwhile, it asks again once Settings shows; sent before the lawyer's last request, it is stale.
          if (next !== undefined && showing.current) {
            resume.current = false;
            if (sent === generation.current) show(next);
          }
          setPolls((n) => n + 1);
        };
        api.getGitHubAuth().then(answered, () => answered());
      },
      resume.current ? 0 : SIGN_IN_POLL_MS,
    );
    return () => clearTimeout(timer);
  }, [api, show, pending, shown, polls]);

  const request = async (action: RequestedAction, send: () => Promise<GitHubAuthStatus>) => {
    generation.current += 1;
    setBusy(true);
    setFailure(undefined);
    let next: GitHubAuthStatus | undefined;
    try {
      next = await send();
    } catch (error) {
      // Refused: signed in meanwhile, or the service uses its own token; it shows which.
      if (action === "signIn") next = isConflict(error) ? await api.getGitHubAuth().catch(() => FAILED) : FAILED;
    }
    generation.current += 1;
    if (!alive.current) return;
    setBusy(false);
    if (next !== undefined) {
      show(next, true);
      return;
    }
    // Cancelling or signing out failed: the sign-in is still as it showed, and the button can be pressed again.
    if (action !== "signIn") {
      setFailure(action);
      say(t(FAILURE_KEYS[action]));
    }
  };

  const signIn = () => {
    setCopies(0);
    void request("signIn", () => api.startGitHubSignIn());
  };
  const cancel = () => void request("cancel", () => api.cancelGitHubSignIn());
  const signOut = () => void request("signOut", () => api.signOutGitHub());

  const copy = async () => {
    const userCode = status?.userCode;
    if (userCode === undefined) return;
    try {
      await copyText(userCode);
      if (!alive.current) return;
      setCopies((n) => n + 1);
      say(t("settings.github.copied"));
    } catch {
      // Some Office webviews refuse the clipboard: the code is selected, to copy by hand.
      if (code.current !== null) selectContents(code.current);
    }
  };
  const openGitHub = () => {
    if (status?.verificationUri !== undefined) openInBrowser(status.verificationUri);
  };

  if (status === undefined) return null;
  const failureBar = (action: FailedAction) =>
    failure === action && (
      <MessageBar className={styles.notice} intent="error" layout="multiline" aria-labelledby={failureId}>
        <MessageBarBody id={failureId}>{t(FAILURE_KEYS[action])}</MessageBarBody>
      </MessageBar>
    );
  const describedBy = (...ids: (string | false)[]) => ids.filter((id) => id !== false).join(" ") || undefined;
  return (
    <div ref={card} className={styles.root}>
      {status.state === "env" && (
        <>
          <p
            ref={mainControl}
            className={styles.status}
            tabIndex={-1}
            aria-describedby={status.rejected === true ? noticeId : undefined}
          >
            {t("settings.github.env")}
          </p>
          {status.rejected === true && (
            <MessageBar className={styles.notice} intent="error" layout="multiline" aria-labelledby={noticeId}>
              <MessageBarBody id={noticeId}>{t("settings.github.envRejected")}</MessageBarBody>
            </MessageBar>
          )}
        </>
      )}
      {status.state === "signed_in" && (
        <>
          <div className={styles.row}>
            <p id={statusId} className={styles.status}>
              {status.login === undefined
                ? t("settings.github.signedInNoLogin")
                : t("settings.github.signedIn", { login: status.login })}
            </p>
            <Button
              ref={mainControl}
              aria-describedby={describedBy(
                statusId,
                status.saved === false && noticeId,
                failure === "signOut" && failureId,
              )}
              disabledFocusable={busy}
              onClick={signOut}
            >
              {t("settings.github.signOut")}
            </Button>
          </div>
          {status.saved === false && (
            <MessageBar className={styles.notice} intent="warning" layout="multiline" aria-labelledby={noticeId}>
              <MessageBarBody id={noticeId}>{t("settings.github.notSaved")}</MessageBarBody>
            </MessageBar>
          )}
          {failureBar("signOut")}
        </>
      )}
      {status.state === "pending" && (
        <div className={styles.pending}>
          <p className={styles.label}>{t("settings.github.enterCode")}</p>
          <div className={styles.codeRow}>
            <output ref={code} className={styles.code} aria-label={t("settings.github.code")}>
              {status.userCode}
            </output>
            {copies > 0 && <span className={styles.copied}>{t("settings.github.copied")}</span>}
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
          {failureBar("cancel")}
          <Button
            className={styles.cancel}
            appearance="subtle"
            aria-describedby={describedBy(failure === "cancel" && failureId)}
            disabledFocusable={busy}
            onClick={cancel}
          >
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
            aria-labelledby={failureId}
          >
            <MessageBarBody id={failureId}>{t(ERROR_KEYS[status.error])}</MessageBarBody>
            <MessageBarActions>
              <Button ref={mainControl} aria-describedby={failureId} disabledFocusable={busy} onClick={signIn}>
                {t("settings.github.tryAgain")}
              </Button>
            </MessageBarActions>
          </MessageBar>
        ))}
      {/* Fluent's MessageBar says nothing without an announcer, which the pane doesn't have: this region does. */}
      <div className={styles.visuallyHidden} aria-live="polite" data-testid="sign-in-announcer">
        {announcement !== undefined && <span key={announcement.seq}>{announcement.text}</span>}
      </div>
    </div>
  );
}
