import { FluentProvider, webLightTheme } from "@fluentui/react-components";
import { CounselError, createFakeWordDocument, northwindMsa } from "@counsel/office-gateway";
import type { GitHubAuthStatus, ProvidersResponse } from "@counsel/shared";
import { act, cleanup, fireEvent, render, screen, within } from "@testing-library/react";
import { afterEach, beforeEach, describe, expect, test, vi } from "vitest";
import { App } from "../src/app/App";
import type { KeyValueStore } from "../src/platform/storage";
import { t } from "../src/strings/t";
import { deferred, fakeHost, fakeService, memoryStore } from "./threadHarness";

const RUNNER_KEY = "counsel.runner";
const SIGN_IN = "Sign in with GitHub";
const SIGN_IN_FIRST = "Copilot needs you to sign in first.";
const DENIED = "GitHub didn't get your approval. Try again.";
const EXPIRED = "The code expired. Try again.";
const FAILED = "Counsel couldn't sign you in. Try again.";
const NOT_SAVED = "Counsel couldn't save the sign-in on this machine; it lasts until the service restarts.";
const ENV = "Using GITHUB_TOKEN from the service's settings";
const ENV_REJECTED = "GitHub refused this token. Replace GITHUB_TOKEN in the service's settings.";
const CODE = "WDJB-MJHT";
const VERIFICATION_URI = "https://github.com/login/device";

const signedOut: GitHubAuthStatus = { state: "signed_out" };
const pending: GitHubAuthStatus = {
  state: "pending",
  userCode: CODE,
  verificationUri: VERIFICATION_URI,
  expiresAt: "2026-12-08T16:15:00.000Z",
};
const signedIn: GitHubAuthStatus = { state: "signed_in", login: "ada-counsel", saved: true };

const copilotSignedOut: ProvidersResponse = {
  default: "mock",
  providers: [
    { id: "mock", available: true, models: [] },
    { id: "copilot", available: false, models: [] },
  ],
};
const copilotSignedIn: ProvidersResponse = {
  default: "mock",
  providers: [
    { id: "mock", available: true, models: [] },
    { id: "copilot", available: true, models: [{ id: "gpt-5", name: "GPT-5" }] },
  ],
};

/** With fake timers: runs `fn`, then lets `ms` pass, settling the promises along the way. */
const advance = (ms: number, fn: () => void = () => undefined) =>
  act(async () => {
    fn();
    await vi.advanceTimersByTimeAsync(ms);
  });

/** Focuses `element` and clicks it, as a click on a button does. */
const press = (element: HTMLElement) =>
  advance(0, () => {
    element.focus();
    fireEvent.click(element);
  });

/** Local storage with `provider` chosen as the runner. */
function runnerStore(provider: "mock" | "copilot" = "copilot"): KeyValueStore {
  const storage = memoryStore();
  storage.set(RUNNER_KEY, JSON.stringify({ provider }));
  return storage;
}

/** The pane whose service's GitHub sign-in is `auth` and whose runners are `providers`, with Settings open. */
async function openSettings(
  init: { auth?: GitHubAuthStatus; providers?: ProvidersResponse; storage?: KeyValueStore } = {},
) {
  const { api } = fakeService();
  api.getGitHubAuth.mockResolvedValue(init.auth ?? signedOut);
  api.getProviders.mockResolvedValue(init.providers ?? copilotSignedOut);
  render(
    <FluentProvider theme={webLightTheme}>
      <App host={fakeHost(createFakeWordDocument(northwindMsa))} api={api} storage={init.storage ?? runnerStore()} />
    </FluentProvider>,
  );
  await advance(0);
  await advance(0, () => fireEvent.click(screen.getByRole("button", { name: t("settings.title") })));
  return { api };
}

const button = (name: string) => screen.getByRole<HTMLButtonElement>("button", { name });
const queryButton = (name: string) => screen.queryByRole<HTMLButtonElement>("button", { name });
const code = () => screen.queryByLabelText("One-time code");
const settingsHeading = () => screen.queryByRole("heading", { name: t("settings.title") });
const ANNOUNCER = "sign-in-announcer";
const announcer = () => screen.getByTestId(ANNOUNCER);
/** Text shown on screen, not just said by the live region. */
const shownText = (text: string) =>
  screen.queryByText(text, { ignore: `script, style, [data-testid=${ANNOUNCER}] *` });
/** What the card's live region says now. */
const announced = () => announcer().textContent;
/** The text `element` is described by. */
const description = (element: HTMLElement) =>
  (element.getAttribute("aria-describedby") ?? "")
    .split(" ")
    .filter((id) => id !== "")
    .map((id) => document.getElementById(id)?.textContent ?? "")
    .join(" ");
const showTab = (name: string) => advance(0, () => fireEvent.click(screen.getByRole("tab", { name })));

const originalClipboard = Object.getOwnPropertyDescriptor(navigator, "clipboard");
const originalExecCommand = Object.getOwnPropertyDescriptor(document, "execCommand");

function stubClipboard(writeText: (text: string) => Promise<void>, execCommand = false) {
  Object.defineProperty(navigator, "clipboard", { value: { writeText }, configurable: true });
  Object.defineProperty(document, "execCommand", { value: () => execCommand, configurable: true });
}

beforeEach(() => {
  vi.useFakeTimers({ toFake: ["setTimeout", "clearTimeout"] });
});

afterEach(() => {
  cleanup();
  vi.useRealTimers();
  vi.restoreAllMocks();
  vi.unstubAllGlobals();
  if (originalClipboard) Object.defineProperty(navigator, "clipboard", originalClipboard);
  else Reflect.deleteProperty(navigator, "clipboard");
  if (originalExecCommand) Object.defineProperty(document, "execCommand", originalExecCommand);
  else Reflect.deleteProperty(document, "execCommand");
});

describe("Sign in with GitHub", () => {
  test("sign-in shows the code, opens GitHub and ends signed in", async () => {
    const { api } = await openSettings({ storage: runnerStore("mock") });
    // Only Copilot signs in.
    expect(queryButton(SIGN_IN)).toBeNull();
    expect(api.getGitHubAuth).not.toHaveBeenCalled();

    await advance(0, () => fireEvent.click(screen.getByRole("radio", { name: "GitHub Copilot" })));
    expect(screen.getByText(SIGN_IN_FIRST)).toBeTruthy();
    api.startGitHubSignIn.mockResolvedValue(pending);
    api.getGitHubAuth.mockResolvedValue(pending);
    await press(button(SIGN_IN));

    expect(api.startGitHubSignIn).toHaveBeenCalledTimes(1);
    expect(screen.getByText("Enter this code on GitHub")).toBeTruthy();
    expect(code()?.tagName).toBe("OUTPUT");
    expect(code()?.textContent).toBe(CODE);
    expect(screen.getByText("Waiting for you to approve…")).toBeTruthy();
    expect(document.activeElement).toBe(button("Copy code"));

    const writeText = vi.fn(() => Promise.resolve());
    stubClipboard(writeText);
    await press(button("Copy code"));
    expect(writeText).toHaveBeenCalledWith(CODE);
    expect(within(code()?.parentElement ?? document.body).getByText("Copied")).toBeTruthy();
    expect(announced()).toBe("Copied");

    // Inside Office, GitHub opens in the browser through Office; elsewhere in a new tab.
    const openBrowserWindow = vi.fn();
    vi.stubGlobal("Office", { context: { ui: { openBrowserWindow } } });
    const open = vi.spyOn(window, "open").mockReturnValue(null);
    await press(button("Open GitHub"));
    expect(openBrowserWindow).toHaveBeenCalledWith(VERIFICATION_URI);
    expect(open).not.toHaveBeenCalled();
    vi.unstubAllGlobals();
    await press(button("Open GitHub"));
    expect(open).toHaveBeenCalledWith(VERIFICATION_URI, "_blank", "noopener");

    // It asks the service every 3 s while GitHub waits for the approval.
    api.getGitHubAuth.mockClear();
    await advance(2999);
    expect(api.getGitHubAuth).not.toHaveBeenCalled();
    await advance(1);
    expect(api.getGitHubAuth).toHaveBeenCalledTimes(1);
    expect(code()?.textContent).toBe(CODE);

    api.getGitHubAuth.mockResolvedValue(signedIn);
    api.getProviders.mockResolvedValue(copilotSignedIn);
    await advance(3000);
    expect(screen.getByText("Signed in as ada-counsel")).toBeTruthy();
    expect(document.activeElement).toBe(button("Sign out"));
    expect(code()).toBeNull();
    // Copilot is available now, with its models.
    expect(api.getProviders).toHaveBeenCalledTimes(2);
    expect(screen.queryByText(SIGN_IN_FIRST)).toBeNull();
    await advance(0, () => fireEvent.click(screen.getByRole("combobox", { name: "Model" })));
    expect(screen.getByRole("option", { name: "GPT-5" })).toBeTruthy();
    await advance(0, () => fireEvent.keyDown(screen.getByRole("combobox", { name: "Model" }), { key: "Escape" }));
    // Signed in, it stops asking.
    await advance(9000);
    expect(api.getGitHubAuth).toHaveBeenCalledTimes(2);

    api.signOutGitHub.mockResolvedValue(signedOut);
    api.getProviders.mockResolvedValue(copilotSignedOut);
    await press(button("Sign out"));
    expect(api.signOutGitHub).toHaveBeenCalledTimes(1);
    expect(document.activeElement).toBe(button(SIGN_IN));
    expect(api.getProviders).toHaveBeenCalledTimes(3);
    expect(screen.getByText(SIGN_IN_FIRST)).toBeTruthy();
  });

  test("a code that can't be copied is selected instead", async () => {
    const { api } = await openSettings({ auth: pending });
    stubClipboard(() => Promise.reject(new DOMException("Denied", "NotAllowedError")));

    await press(button("Copy code"));

    expect(window.getSelection()?.toString()).toBe(CODE);
    expect(screen.queryByText("Copied")).toBeNull();
    expect(shownText(FAILED)).toBeNull();
    expect(announced()).toBe("");
    expect(code()?.textContent).toBe(CODE);
    expect(api.startGitHubSignIn).not.toHaveBeenCalled();
  });

  test("Open GitHub opens only a web page", async () => {
    await openSettings({ auth: { ...pending, verificationUri: "javascript:alert(1)" } });
    const openBrowserWindow = vi.fn();
    vi.stubGlobal("Office", { context: { ui: { openBrowserWindow } } });
    const open = vi.spyOn(window, "open").mockReturnValue(null);

    await press(button("Open GitHub"));

    expect(openBrowserWindow).not.toHaveBeenCalled();
    expect(open).not.toHaveBeenCalled();
  });

  test("denied and expired attempts say so and offer Try again", async () => {
    const { api } = await openSettings();
    api.startGitHubSignIn.mockResolvedValue(pending);
    api.getGitHubAuth.mockResolvedValue({ state: "signed_out", error: "denied" });
    await press(button(SIGN_IN));

    await advance(3000);
    expect(shownText(DENIED)).toBeTruthy();
    expect(code()).toBeNull();
    expect(queryButton(SIGN_IN)).toBeNull();
    expect(document.activeElement).toBe(button("Try again"));
    // Said, and Try again says why.
    expect(announced()).toBe(DENIED);
    expect(description(button("Try again"))).toBe(DENIED);
    expect(screen.getByRole("group", { name: DENIED })).toBeTruthy();
    const polls = api.getGitHubAuth.mock.calls.length;
    await advance(9000);
    expect(api.getGitHubAuth).toHaveBeenCalledTimes(polls);

    api.getGitHubAuth.mockResolvedValue({ state: "signed_out", error: "expired" });
    await press(button("Try again"));
    expect(api.startGitHubSignIn).toHaveBeenCalledTimes(2);
    expect(code()?.textContent).toBe(CODE);
    expect(shownText(DENIED)).toBeNull();

    await advance(3000);
    expect(shownText(EXPIRED)).toBeTruthy();
    expect(document.activeElement).toBe(button("Try again"));
    expect(announced()).toBe(EXPIRED);
    expect(description(button("Try again"))).toBe(EXPIRED);
  });

  test("a sign-in that can't start says so and offers Try again", async () => {
    const { api } = await openSettings();
    api.startGitHubSignIn.mockRejectedValueOnce(
      new CounselError({ kind: "network", userMessageKey: "run.failed.generic" }),
    );
    await press(button(SIGN_IN));
    expect(shownText(FAILED)).toBeTruthy();
    expect(document.activeElement).toBe(button("Try again"));
    expect(announced()).toBe(FAILED);
    expect(description(button("Try again"))).toBe(FAILED);
    const said = announcer().firstElementChild;

    // The service couldn't reach GitHub: the same failure again is said again.
    api.startGitHubSignIn.mockResolvedValueOnce({ state: "signed_out", error: "failed" });
    await press(button("Try again"));
    expect(shownText(FAILED)).toBeTruthy();
    expect(document.activeElement).toBe(button("Try again"));
    expect(announced()).toBe(FAILED);
    expect(announcer().firstElementChild).not.toBe(said);

    // Signed in meanwhile: the service refuses a new sign-in, and the card shows the account.
    api.startGitHubSignIn.mockRejectedValueOnce(
      new CounselError({
        kind: "api",
        userMessageKey: "run.failed.protocol_error",
        debug: { status: 409, code: "protocol_error" },
      }),
    );
    api.getGitHubAuth.mockResolvedValue(signedIn);
    await press(button("Try again"));
    expect(screen.getByText("Signed in as ada-counsel")).toBeTruthy();
    expect(shownText(FAILED)).toBeNull();
    expect(api.getProviders).toHaveBeenCalledTimes(2);
  });

  test("Cancel returns to Sign in with GitHub", async () => {
    const { api } = await openSettings();
    api.startGitHubSignIn.mockResolvedValue(pending);
    api.getGitHubAuth.mockResolvedValue(pending);
    await press(button(SIGN_IN));
    api.cancelGitHubSignIn.mockResolvedValue(signedOut);

    await press(button("Cancel"));

    expect(api.cancelGitHubSignIn).toHaveBeenCalledTimes(1);
    expect(code()).toBeNull();
    expect(document.activeElement).toBe(button(SIGN_IN));
    const polls = api.getGitHubAuth.mock.calls.length;
    await advance(9000);
    expect(api.getGitHubAuth).toHaveBeenCalledTimes(polls);
  });

  test("a poll that answers after Cancel doesn't bring the code back", async () => {
    const { api } = await openSettings({ auth: pending });
    const late = deferred<GitHubAuthStatus>();
    api.getGitHubAuth.mockReturnValueOnce(late.promise);
    await advance(3000);
    expect(api.getGitHubAuth).toHaveBeenCalledTimes(2);
    const cancelled = deferred<GitHubAuthStatus>();
    api.cancelGitHubSignIn.mockReturnValueOnce(cancelled.promise);
    await press(button("Cancel"));

    // The poll answers just after the cancel, before either shows.
    await advance(0, () => {
      cancelled.resolve(signedOut);
      late.resolve(pending);
    });

    expect(code()).toBeNull();
    expect(button(SIGN_IN)).toBeTruthy();
    await advance(9000);
    expect(api.getGitHubAuth).toHaveBeenCalledTimes(2);
  });

  test("a Cancel or Sign out that fails says so", async () => {
    const { api } = await openSettings({ auth: pending });
    api.cancelGitHubSignIn.mockRejectedValueOnce(
      new CounselError({ kind: "network", userMessageKey: "run.failed.generic" }),
    );

    await press(button("Cancel"));

    expect(shownText(FAILED)).toBeTruthy();
    expect(announced()).toBe(FAILED);
    expect(document.activeElement).toBe(button("Cancel"));
    expect(description(button("Cancel"))).toBe(FAILED);
    // Still pending: it keeps asking, and Cancel can be sent again.
    expect(code()?.textContent).toBe(CODE);
    api.getGitHubAuth.mockResolvedValue(signedIn);
    await advance(3000);
    expect(screen.getByText("Signed in as ada-counsel")).toBeTruthy();
    expect(shownText(FAILED)).toBeNull();

    api.signOutGitHub.mockRejectedValueOnce(
      new CounselError({ kind: "network", userMessageKey: "run.failed.generic" }),
    );
    await press(button("Sign out"));
    const signOutFailed = "Counsel couldn't sign you out. Try again.";
    expect(shownText(signOutFailed)).toBeTruthy();
    expect(announced()).toBe(signOutFailed);
    expect(document.activeElement).toBe(button("Sign out"));
    expect(description(button("Sign out"))).toBe(`Signed in as ada-counsel ${signOutFailed}`);

    await press(button("Sign out"));
    expect(button(SIGN_IN)).toBeTruthy();
    expect(shownText(signOutFailed)).toBeNull();
  });

  test("polling waits while Settings is behind another tab", async () => {
    const { api } = await openSettings({ auth: pending });
    await advance(3000);
    expect(api.getGitHubAuth).toHaveBeenCalledTimes(2);

    // Hidden with a poll on its way: its answer waits for Settings to show again.
    const hidden = deferred<GitHubAuthStatus>();
    api.getGitHubAuth.mockReturnValueOnce(hidden.promise);
    await advance(3000);
    expect(api.getGitHubAuth).toHaveBeenCalledTimes(3);
    await showTab(t("tabs.agents"));
    await advance(0, () => hidden.resolve(signedIn));
    await advance(9000);
    expect(api.getGitHubAuth).toHaveBeenCalledTimes(3);
    expect(api.getProviders).toHaveBeenCalledTimes(1);

    // Shown again, it asks at once, then every 3 s.
    api.getGitHubAuth.mockResolvedValue(pending);
    await showTab(t("tabs.threads"));
    await advance(0);
    expect(api.getGitHubAuth).toHaveBeenCalledTimes(4);
    expect(code()?.textContent).toBe(CODE);
    await advance(2999);
    expect(api.getGitHubAuth).toHaveBeenCalledTimes(4);
    await advance(1);
    expect(api.getGitHubAuth).toHaveBeenCalledTimes(5);
  });

  test("polling stops when Settings closes", async () => {
    // Settings opens while a sign-in is pending: the code shows, and focus stays on the title.
    const { api } = await openSettings({ auth: pending });
    expect(code()?.textContent).toBe(CODE);
    expect(document.activeElement).toBe(settingsHeading());
    expect(api.getGitHubAuth).toHaveBeenCalledTimes(1);

    // One request at a time: a slow answer holds the next poll back.
    const slow = deferred<GitHubAuthStatus>();
    api.getGitHubAuth.mockReturnValueOnce(slow.promise);
    await advance(3000);
    expect(api.getGitHubAuth).toHaveBeenCalledTimes(2);
    await advance(9000);
    expect(api.getGitHubAuth).toHaveBeenCalledTimes(2);
    await advance(0, () => slow.resolve(pending));
    await advance(3000);
    expect(api.getGitHubAuth).toHaveBeenCalledTimes(3);

    const late = deferred<GitHubAuthStatus>();
    api.getGitHubAuth.mockReturnValueOnce(late.promise);
    await advance(3000);
    expect(api.getGitHubAuth).toHaveBeenCalledTimes(4);
    await advance(0, () => fireEvent.click(button("Back to the thread")));
    expect(settingsHeading()).toBeNull();
    await advance(0, () => late.resolve(signedIn));
    await advance(9000);
    expect(api.getGitHubAuth).toHaveBeenCalledTimes(4);
    expect(api.getProviders).toHaveBeenCalledTimes(1);
  });

  test("env sign-in has no sign-out", async () => {
    const { api } = await openSettings({ auth: { state: "env" }, providers: copilotSignedIn });

    expect(screen.getByText("Using GITHUB_TOKEN from the service's settings")).toBeTruthy();
    expect(queryButton("Sign out")).toBeNull();
    expect(queryButton(SIGN_IN)).toBeNull();
    expect(shownText(ENV_REJECTED)).toBeNull();
    await advance(9000);
    expect(api.getGitHubAuth).toHaveBeenCalledTimes(1);
  });

  test("a GITHUB_TOKEN GitHub refused says to replace it, under the line that names it", async () => {
    await openSettings({ auth: { state: "env", rejected: true }, providers: copilotSignedIn });

    const env = screen.getByText(ENV);
    const refused = shownText(ENV_REJECTED);
    expect(refused).toBeTruthy();
    expect(env.compareDocumentPosition(refused!)).toBe(Node.DOCUMENT_POSITION_FOLLOWING);
    expect(description(env)).toBe(ENV_REJECTED);
    expect(queryButton(SIGN_IN)).toBeNull();
  });

  test("a sign-in the service couldn't save says it lasts until the service restarts", async () => {
    const { api } = await openSettings({ auth: pending });
    button("Copy code").focus();
    api.getGitHubAuth.mockResolvedValue({ state: "signed_in", login: "ada-counsel", saved: false });
    await advance(3000);
    expect(screen.getByText("Signed in as ada-counsel")).toBeTruthy();
    expect(shownText(NOT_SAVED)).toBeTruthy();
    expect(announced()).toBe(NOT_SAVED);
    expect(document.activeElement).toBe(button("Sign out"));
    expect(description(button("Sign out"))).toBe(`Signed in as ada-counsel ${NOT_SAVED}`);
    cleanup();

    // Opened signed in already, it says nothing, and Sign out still tells.
    await openSettings({ auth: { state: "signed_in", login: "ada-counsel", saved: false } });
    expect(announced()).toBe("");
    expect(description(button("Sign out"))).toBe(`Signed in as ada-counsel ${NOT_SAVED}`);
    cleanup();

    // GitHub didn't say which account: it says signed in all the same.
    await openSettings({ auth: { state: "signed_in", saved: true } });
    expect(screen.getByText("Signed in to GitHub")).toBeTruthy();
    expect(screen.queryByText(/couldn't save the sign-in/)).toBeNull();
    expect(button("Sign out")).toBeTruthy();
  });
});
