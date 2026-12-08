import { FluentProvider, webLightTheme } from "@fluentui/react-components";
import { CounselError, createFakeWordDocument, northwindMsa } from "@counsel/office-gateway";
import type { ProvidersResponse, StartRunRequest } from "@counsel/shared";
import { act, cleanup, fireEvent, render, screen } from "@testing-library/react";
import { afterEach, describe, expect, test, vi } from "vitest";
import { App } from "../src/app/App";
import type { KeyValueStore } from "../src/platform/storage";
import { createSettingsStore } from "../src/settings/settingsStore";
import { t } from "../src/strings/t";
import { completed, fakeHost, fakeService, memoryStore } from "./threadHarness";

const RUNNER_KEY = "counsel.runner";
const MOCK = "Mock (no AI, scripted)";
const COPILOT = "GitHub Copilot";
const SIGN_IN_FIRST = "Copilot needs you to sign in first.";

/** The service's runners: the mock, and Copilot signed in with two models. */
const signedIn: ProvidersResponse = {
  default: "mock",
  providers: [
    { id: "mock", available: true, models: [] },
    {
      id: "copilot",
      available: true,
      models: [
        { id: "gpt-5", name: "GPT-5" },
        { id: "claude-sonnet-4.5", name: "Claude Sonnet 4.5" },
      ],
    },
  ],
};

/** Copilot isn't signed in: it lists no models. */
const signedOut: ProvidersResponse = {
  default: "mock",
  providers: [
    { id: "mock", available: true, models: [] },
    { id: "copilot", available: false, models: [] },
  ],
};

/** Runs `fn`, then lets every pending promise chain settle, inside `act`. */
async function settle(fn: () => void = () => undefined): Promise<void> {
  await act(async () => {
    fn();
    await new Promise<void>((resolve) => setTimeout(resolve, 0));
  });
}

/** The pane on a fake service listing `providers` and the Northwind MSA, keeping the lawyer's choices in `storage`. */
async function renderApp(storage: KeyValueStore = memoryStore(), providers: ProvidersResponse = signedIn) {
  const { api, feed } = fakeService();
  api.getProviders.mockResolvedValue(providers);
  const host = fakeHost(createFakeWordDocument(northwindMsa));
  render(
    <FluentProvider theme={webLightTheme}>
      <App host={host} api={api} storage={storage} />
    </FluentProvider>,
  );
  await settle();
  return { api, feed, host };
}

const settingsButton = () => screen.getByRole<HTMLButtonElement>("button", { name: t("settings.title") });
const settingsHeading = () => screen.queryByRole("heading", { name: t("settings.title") });
const historyButton = () => screen.getByRole<HTMLButtonElement>("button", { name: t("history.title") });
const historyHeading = () => screen.queryByRole("heading", { name: t("history.title") });
const back = () => screen.getByRole("button", { name: "Back to the thread" });
const runner = (name: string) => screen.getByRole<HTMLInputElement>("radio", { name });
const modelField = () => screen.queryByRole<HTMLButtonElement>("combobox", { name: "Model" });
const prompt = () => screen.queryByRole<HTMLTextAreaElement>("textbox", { name: t("composer.label") });
const saved = (storage: KeyValueStore) => JSON.parse(storage.get(RUNNER_KEY) ?? "null") as unknown;

/** The run request the nth run sent. */
const sent = (api: ReturnType<typeof fakeService>["api"], n: number): StartRunRequest | undefined =>
  api.createRun.mock.calls[n]?.[0];

/** Types `text` in the composer and sends it, then waits until the run is streaming. */
async function ask(text = "What is the term?") {
  const box = prompt();
  if (box === null) throw new Error("The composer isn't shown");
  fireEvent.change(box, { target: { value: text } });
  await settle(() => fireEvent.keyDown(box, { key: "Enter" }));
}

/** Opens the model list and picks `name`. */
async function pickModel(name: string) {
  const field = modelField();
  if (field === null) throw new Error("The model list isn't shown");
  await settle(() => fireEvent.click(field));
  await settle(() => fireEvent.click(screen.getByRole("option", { name })));
}

afterEach(() => {
  cleanup();
  vi.restoreAllMocks();
});

describe("Settings", () => {
  test("the runner choice persists and runs send it", async () => {
    const storage = memoryStore();
    const { api, feed, host } = await renderApp(storage);
    await ask();
    expect(sent(api, 0)).toMatchObject({ provider: "mock" });

    // Chosen while a run is active, it applies to the next run.
    await settle(() => fireEvent.click(settingsButton()));
    expect(screen.getByRole("radiogroup", { name: "Runner" })).toBeTruthy();
    expect(runner(MOCK).checked).toBe(true);
    await settle(() => fireEvent.click(runner(COPILOT)));
    expect(runner(COPILOT).checked).toBe(true);
    expect(saved(storage)).toEqual({ provider: "copilot" });
    // Kept on this machine, never in the document.
    expect(host.settings.get(RUNNER_KEY)).toBeUndefined();
    expect(api.createRun).toHaveBeenCalledTimes(1);
    await settle(() => feed("run-1").push([1, completed]));

    await settle(() => fireEvent.click(back()));
    await ask("And the renewal?");
    expect(sent(api, 1)).toMatchObject({ provider: "copilot" });
    expect(sent(api, 1)).not.toHaveProperty("model");
    await settle(() => feed("run-2").push([1, completed]));
    cleanup();

    // The pane opened again starts with the choice.
    const reopened = await renderApp(storage);
    await settle(() => fireEvent.click(settingsButton()));
    expect(runner(COPILOT).checked).toBe(true);
    await settle(() => fireEvent.click(back()));
    await ask();
    expect(sent(reopened.api, 0)).toMatchObject({ provider: "copilot" });
    await settle(() => reopened.feed("run-1").push([1, completed]));
  });

  test("a saved choice that can't be read is Mock", () => {
    for (const stored of ["{not json", JSON.stringify({ provider: "anthropic" }), JSON.stringify({ model: "gpt-5" })]) {
      const storage = memoryStore();
      storage.set(RUNNER_KEY, stored);
      expect(createSettingsStore(storage).getState().runner).toEqual({ provider: "mock" });
    }
  });

  test("the model list comes from the service and Default sends no model", async () => {
    const storage = memoryStore();
    // A model the service no longer lists.
    storage.set(RUNNER_KEY, JSON.stringify({ provider: "mock", model: "gpt-4" }));
    const { api, feed } = await renderApp(storage);

    await settle(() => fireEvent.click(settingsButton()));
    expect(api.getProviders).toHaveBeenCalledTimes(1);
    // Only Copilot has a model to choose.
    expect(modelField()).toBeNull();
    // It falls back to Default, saved.
    expect(saved(storage)).toEqual({ provider: "mock" });

    await settle(() => fireEvent.click(runner(COPILOT)));
    expect(modelField()?.textContent).toBe("Default");
    await settle(() => fireEvent.click(modelField() ?? document.body));
    expect(screen.getAllByRole("option").map((option) => option.textContent)).toEqual([
      "Default",
      "GPT-5",
      "Claude Sonnet 4.5",
    ]);
    await settle(() => fireEvent.click(screen.getByRole("option", { name: "Claude Sonnet 4.5" })));
    expect(modelField()?.textContent).toBe("Claude Sonnet 4.5");
    expect(saved(storage)).toEqual({ provider: "copilot", model: "claude-sonnet-4.5" });

    await settle(() => fireEvent.click(back()));
    await ask();
    expect(sent(api, 0)).toMatchObject({ provider: "copilot", model: "claude-sonnet-4.5" });
    await settle(() => feed("run-1").push([1, completed]));

    // The list loads each time Settings opens; Default sends no model.
    await settle(() => fireEvent.click(settingsButton()));
    expect(api.getProviders).toHaveBeenCalledTimes(2);
    expect(modelField()?.textContent).toBe("Claude Sonnet 4.5");
    await pickModel("Default");
    expect(saved(storage)).toEqual({ provider: "copilot" });
    await settle(() => fireEvent.click(back()));
    await ask("And the renewal?");
    expect(sent(api, 1)).toMatchObject({ provider: "copilot" });
    expect(sent(api, 1)).not.toHaveProperty("model");
    await settle(() => feed("run-2").push([1, completed]));
  });

  test("an empty model list keeps the saved model, and shows it", async () => {
    // Signed out, or the service couldn't list the models: it doesn't know them, and takes any model.
    const storage = memoryStore();
    storage.set(RUNNER_KEY, JSON.stringify({ provider: "copilot", model: "gpt-5" }));
    const { api, feed } = await renderApp(storage, signedOut);

    await settle(() => fireEvent.click(settingsButton()));
    expect(saved(storage)).toEqual({ provider: "copilot", model: "gpt-5" });
    expect(modelField()?.textContent).toBe("gpt-5");
    await settle(() => fireEvent.click(modelField() ?? document.body));
    expect(screen.getAllByRole("option").map((option) => option.textContent)).toEqual(["Default", "gpt-5"]);
    await settle(() => fireEvent.keyDown(modelField() ?? document.body, { key: "Escape" }));

    await settle(() => fireEvent.click(back()));
    await ask();
    expect(sent(api, 0)).toMatchObject({ provider: "copilot", model: "gpt-5" });
    await settle(() => feed().push([1, completed]));
  });

  test("when the runners can't load, the choice stays and the model list is hidden", async () => {
    const storage = memoryStore();
    storage.set(RUNNER_KEY, JSON.stringify({ provider: "copilot", model: "gpt-5" }));
    const { api, feed } = await renderApp(storage);
    api.getProviders.mockRejectedValue(new CounselError({ kind: "network", userMessageKey: "run.failed.generic" }));

    await settle(() => fireEvent.click(settingsButton()));

    expect(runner(COPILOT).checked).toBe(true);
    expect(modelField()).toBeNull();
    expect(screen.queryByText(SIGN_IN_FIRST)).toBeNull();
    expect(saved(storage)).toEqual({ provider: "copilot", model: "gpt-5" });
    // The runner can still be changed.
    await settle(() => fireEvent.click(runner(MOCK)));
    await settle(() => fireEvent.click(runner(COPILOT)));
    expect(saved(storage)).toEqual({ provider: "copilot", model: "gpt-5" });

    await settle(() => fireEvent.click(back()));
    await ask();
    expect(sent(api, 0)).toMatchObject({ provider: "copilot", model: "gpt-5" });
    await settle(() => feed().push([1, completed]));
  });

  test("a Copilot run that fails signed out says so and points to Settings", async () => {
    const { api, feed } = await renderApp(memoryStore(), signedOut);
    await settle(() => fireEvent.click(settingsButton()));
    expect(screen.queryByText(SIGN_IN_FIRST)).toBeNull();
    // Copilot can be chosen signed out, and then says what it needs.
    await settle(() => fireEvent.click(runner(COPILOT)));
    expect(runner(COPILOT).checked).toBe(true);
    const hint = screen.getByText(SIGN_IN_FIRST);
    expect(runner(COPILOT).getAttribute("aria-describedby")).toContain(hint.id);
    expect(modelField()?.textContent).toBe("Default");

    await settle(() => fireEvent.click(back()));
    await ask();
    expect(sent(api, 0)).toMatchObject({ provider: "copilot" });
    await settle(() =>
      feed().push([
        1,
        {
          type: "run.failed",
          error: { code: "provider_unavailable", message: "Not signed in", correlationId: "corr-1" },
        },
      ]),
    );

    expect(screen.getByText("Copilot isn't signed in on this machine. Sign in from Settings.")).toBeTruthy();
  });

  test("Esc closes Settings without stopping a run", async () => {
    const storage = memoryStore();
    storage.set(RUNNER_KEY, JSON.stringify({ provider: "copilot" }));
    const { api, feed } = await renderApp(storage);
    await ask();
    await settle(() => fireEvent.click(settingsButton()));
    expect(settingsButton().getAttribute("aria-expanded")).toBe("true");
    expect(document.activeElement).toBe(settingsHeading());

    // Esc in the open model list only closes the list.
    await settle(() => fireEvent.click(modelField() ?? document.body));
    expect(screen.getByRole("listbox")).toBeTruthy();
    await settle(() => fireEvent.keyDown(modelField() ?? document.body, { key: "Escape" }));
    expect(screen.queryByRole("listbox")).toBeNull();
    expect(settingsHeading()).toBeTruthy();

    await settle(() => fireEvent.keyDown(document.activeElement ?? document.body, { key: "Escape" }));

    expect(settingsHeading()).toBeNull();
    expect(settingsButton().getAttribute("aria-expanded")).toBe("false");
    expect(api.cancelRun).not.toHaveBeenCalled();
    expect(document.activeElement).toBe(settingsButton());
    expect(screen.getByRole("button", { name: t("composer.stop") })).toBeTruthy();
    await settle(() => feed().push([1, completed]));
  });

  test("Settings shows in the thread's place, and History takes it over", async () => {
    await renderApp();
    fireEvent.change(prompt() ?? document.body, { target: { value: "A draft question" } });

    // From another tab, Settings opens on Threads.
    await settle(() => fireEvent.click(screen.getByRole("tab", { name: t("tabs.agents") })));
    await settle(() => fireEvent.click(settingsButton()));
    expect(screen.getByRole("tab", { name: t("tabs.threads") }).getAttribute("aria-selected")).toBe("true");
    expect(settingsHeading()).toBeTruthy();
    expect(prompt()).toBeNull();

    // History and Settings replace each other.
    await settle(() => fireEvent.click(historyButton()));
    expect(historyHeading()).toBeTruthy();
    expect(settingsHeading()).toBeNull();
    expect(settingsButton().getAttribute("aria-expanded")).toBe("false");
    await settle(() => fireEvent.click(settingsButton()));
    expect(settingsHeading()).toBeTruthy();
    expect(historyHeading()).toBeNull();
    expect(historyButton().getAttribute("aria-expanded")).toBe("false");

    // Back returns to the thread as it was.
    await settle(() => fireEvent.click(back()));
    expect(settingsHeading()).toBeNull();
    expect(prompt()?.value).toBe("A draft question");
    expect(document.activeElement).toBe(settingsButton());

    // The Settings button closes it too.
    await settle(() => fireEvent.click(settingsButton()));
    await settle(() => fireEvent.click(settingsButton()));
    expect(settingsHeading()).toBeNull();
    expect(prompt()).toBeTruthy();
  });
});
