import { expect, test, type Page } from "@playwright/test";
import {
  STUB_GITHUB_LOGIN,
  STUB_REFUSED_TUNNELS_URL,
  STUB_VERIFICATION_URI,
  type RefusedTunnels,
} from "../stubGitHub";
import { chooseRunner, conform, gitHubSignInState, openPane, openSettings, signOutOfGitHub } from "./helpers";

const MOCK = "Mock (no AI, scripted)";
const COPILOT = "GitHub Copilot";
const SIGN_IN_FIRST = "Copilot needs you to sign in first.";

type OpenedWindow = Window & { __opened?: string[] };

/** GitHub's and Copilot's hosts, which no test may reach: the service signs in to the stub GitHub instead. */
const isGitHub = (url: URL): boolean => /(^|\.)github(copilot)?\.com$/.test(url.hostname);

let githubRequests: string[];

test.beforeEach(async ({ page }) => {
  githubRequests = [];
  await page.context().route(isGitHub, async (route) => {
    githubRequests.push(route.request().url());
    await route.abort("blockedbyclient");
  });
});

test.afterEach(() => {
  expect(githubRequests, "requests to GitHub").toEqual([]);
});

/** The tunnels the stub GitHub, the agent's proxy, has refused so far. */
async function refusedTunnels(): Promise<RefusedTunnels> {
  return (await (await fetch(STUB_REFUSED_TUNNELS_URL)).json()) as RefusedTunnels;
}

/** Records the pages the pane opens, as `window.__opened`, instead of opening them. */
async function recordOpenedPages(page: Page): Promise<void> {
  await page.addInitScript(() => {
    const opened: string[] = [];
    (window as OpenedWindow).__opened = opened;
    window.open = (url?: string | URL) => {
      opened.push(String(url));
      return null;
    };
  });
}

test("Settings keeps the runner choice across a reload", async ({ page }) => {
  await openPane(page);
  await openSettings(page);
  await expect(page.getByRole("radio", { name: MOCK })).toBeChecked();
  await chooseRunner(page, COPILOT);

  await page.reload();
  await openSettings(page);
  await expect(page.getByRole("radio", { name: COPILOT })).toBeChecked();
  await expect(page.getByRole("radio", { name: MOCK })).not.toBeChecked();
  await chooseRunner(page, MOCK);

  await page.reload();
  await openSettings(page);
  await expect(page.getByRole("radio", { name: MOCK })).toBeChecked();
  await expect(page.getByRole("radio", { name: COPILOT })).not.toBeChecked();
});

test("choosing Copilot signed out asks to sign in; signing in shows the account", async ({ page }) => {
  test.setTimeout(90_000);
  await page.context().grantPermissions(["clipboard-read", "clipboard-write"]);
  await recordOpenedPages(page);
  // The sign-in is the whole service's, so another test may have left it signed in.
  if ((await gitHubSignInState(page)) !== "signed_out") await signOutOfGitHub(page);
  const tunnelsBefore = (await refusedTunnels()).count;
  try {
    await openPane(page);
    const settings = await openSettings(page);
    await chooseRunner(page, COPILOT);
    await expect(settings.getByText(SIGN_IN_FIRST)).toBeVisible();

    await settings.getByRole("button", { name: "Sign in with GitHub" }).click();
    await expect(settings.getByText("Enter this code on GitHub")).toBeVisible();
    const code = settings.getByRole("status", { name: "One-time code" });
    await expect(code).toHaveText(/^[0-9A-F]{4}-[0-9A-F]{4}$/);
    await expect(settings.getByText("Waiting for you to approve…")).toBeVisible();

    await settings.getByRole("button", { name: "Copy code" }).click();
    await expect(settings.getByTestId("sign-in-announcer")).toHaveText("Copied");
    expect(await page.evaluate(() => navigator.clipboard.readText())).toBe(await code.textContent());

    await settings.getByRole("button", { name: "Open GitHub" }).click();
    expect(await page.evaluate(() => (window as OpenedWindow).__opened)).toEqual([STUB_VERIFICATION_URI]);

    // The stub approves the code on the service's second check, which the pane learns at its next one.
    await expect(settings.getByText(`Signed in as ${STUB_GITHUB_LOGIN}`)).toBeVisible({ timeout: 15_000 });
    await expect(code).toBeHidden();
    // Settings then lists Copilot's models again, which the service gives up on within 20 seconds: the stub, its
    // proxy, forwards nothing.
    await expect(settings.getByText(SIGN_IN_FIRST)).toBeHidden({ timeout: 25_000 });
    // The Copilot runtime that lists them asked the stub for a tunnel, so its traffic went to the proxy, not out.
    await expect
      .poll(async () => (await refusedTunnels()).count, { message: "tunnels the stub refused", timeout: 20_000 })
      .toBeGreaterThan(tunnelsBefore);
    test.info().annotations.push({ type: "refused tunnels", description: (await refusedTunnels()).hosts.join(", ") });

    await settings.getByRole("button", { name: "Sign out" }).click();
    await expect(settings.getByRole("button", { name: "Sign in with GitHub" })).toBeVisible();
    await expect(settings.getByText(SIGN_IN_FIRST)).toBeVisible();
    expect(await gitHubSignInState(page)).toBe("signed_out");
  } finally {
    await signOutOfGitHub(page);
  }
});

test("back on Mock, runs ask for the mock and the conformer still applies", async ({ page }) => {
  await openPane(page);
  await openSettings(page);
  await chooseRunner(page, COPILOT);
  await chooseRunner(page, MOCK);
  await page.getByRole("button", { name: "Back to the thread" }).click();
  await expect(page.getByRole("region", { name: "Settings" })).toBeHidden();

  const runRequest = page.waitForRequest(
    (request) => request.method() === "POST" && new URL(request.url()).pathname.endsWith("/v1/runs"),
  );
  await conform(page);
  const sent = (await runRequest).postDataJSON() as Record<string, unknown>;
  expect(sent.provider).toBe("mock");
  expect(sent).not.toHaveProperty("model");

  await page.getByRole("button", { name: "Apply all (3)" }).click();
  await expect(page.locator('[data-testid="suggestion"][data-status="applied"]')).toHaveCount(3);
  await expect(page.getByText("3 applied · 0 discarded")).toBeVisible();
});
