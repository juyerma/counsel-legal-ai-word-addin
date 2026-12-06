import { FluentProvider, webLightTheme } from "@fluentui/react-components";
import {
  createFakeWordDocument,
  createMemoryDocumentSettings,
  northwindMsa,
  type DocumentSettingsPort,
} from "@counsel/office-gateway";
import type { Matter } from "@counsel/shared";
import { act, cleanup, fireEvent, render, screen, within } from "@testing-library/react";
import { afterEach, describe, expect, test, vi } from "vitest";
import { App } from "../src/app/App";
import { t } from "../src/strings/t";
import { askingStep, completed, delta, fakeHost, fakeService, memoryStore, questionEvent } from "./threadHarness";

const MATTERS: Matter[] = [
  { id: "northwind", name: "Northwind · Supply MSA" },
  { id: "harbor-lane", name: "Harbor Lane · Mutual NDA" },
  { id: "contoso", name: "Contoso · Logistics services" },
];

/** Runs `fn`, then lets every pending promise chain settle, inside `act`. */
async function settle(fn: () => void = () => undefined): Promise<void> {
  await act(async () => {
    fn();
    await new Promise<void>((resolve) => setTimeout(resolve, 0));
  });
}

/** The pane on a fake service with three matters, and the Northwind MSA with `settings` as its settings. */
async function renderApp(settings: DocumentSettingsPort = createMemoryDocumentSettings()) {
  const { api, feed } = fakeService();
  api.getMatters.mockResolvedValue({ matters: MATTERS });
  const host = { ...fakeHost(createFakeWordDocument(northwindMsa)), settings };
  render(
    <FluentProvider theme={webLightTheme}>
      <App host={host} api={api} storage={memoryStore()} />
    </FluentProvider>,
  );
  await settle();
  return { api, feed, host };
}

const tab = (name: string) => screen.getByRole("tab", { name });
const isSelected = (name: string) => tab(name).getAttribute("aria-selected") === "true";
/** The panel a tab controls, shown or not. */
function panel(name: string): HTMLElement {
  const id = tab(name).getAttribute("aria-controls");
  const found = id === null ? null : document.getElementById(id);
  if (found === null) throw new Error(`No panel for the ${name} tab`);
  return found;
}
/** The one panel that is shown. */
const shownPanel = () => screen.getByRole("tabpanel");
const prompt = () => screen.queryByRole<HTMLTextAreaElement>("textbox", { name: t("composer.label") });
const newThread = () => screen.queryByRole("button", { name: t("thread.new") });
const matterButton = (name: string) => screen.getByRole("button", { name: `Matter: ${name}` });
const matterItem = (name: string) => screen.getByRole("menuitemradio", { name });

/** Types `text` in the composer and sends it, then waits until the run is streaming. */
async function ask(text = "What is the term?") {
  const box = prompt();
  if (box === null) throw new Error("The composer isn't shown");
  fireEvent.change(box, { target: { value: text } });
  await settle(() => fireEvent.keyDown(box, { key: "Enter" }));
}

async function pickMatter(current: string, next: string) {
  await settle(() => fireEvent.click(matterButton(current)));
  await settle(() => fireEvent.click(matterItem(next)));
}

afterEach(() => {
  cleanup();
  vi.restoreAllMocks();
  vi.unstubAllGlobals();
});

describe("tabs", () => {
  test("tabs switch content and the thread survives a round trip", async () => {
    const { feed } = await renderApp();
    expect(screen.getAllByRole("tab")).toEqual([tab("Threads"), tab("Agents"), tab("Library")]);
    expect(isSelected("Threads")).toBe(true);
    expect(shownPanel()).toBe(panel("Threads"));
    await ask();
    await settle(() => feed().push([1, delta("The term is ")]));

    await settle(() => fireEvent.click(tab("Agents")));
    expect(isSelected("Agents")).toBe(true);
    expect(shownPanel()).toBe(panel("Agents"));
    expect(screen.getByRole("heading", { name: "Agents" })).toBeTruthy();
    expect(prompt()).toBeNull();

    // The run goes on while another tab is shown.
    await settle(() => feed().push([2, delta("two years.")], [3, completed]));
    await settle(() => fireEvent.click(tab("Library")));
    expect(shownPanel()).toBe(panel("Library"));
    expect(screen.getByRole("heading", { name: "Library" })).toBeTruthy();

    await settle(() => fireEvent.click(tab("Threads")));
    expect(shownPanel()).toBe(panel("Threads"));
    expect(screen.getAllByTestId("run")).toHaveLength(1);
    expect(screen.getByTestId("answer").textContent).toBe("The term is two years.");
    expect(prompt()).toBeTruthy();
  });

  test("arrow keys move between tabs", async () => {
    // Tabster moves focus only between elements laid out on screen; jsdom lays nothing out.
    vi.spyOn(HTMLElement.prototype, "offsetParent", "get").mockImplementation(function (this: HTMLElement) {
      return this.parentElement;
    });
    vi.spyOn(document.body, "getBoundingClientRect").mockReturnValue({
      x: 0,
      y: 0,
      top: 0,
      left: 0,
      right: 320,
      bottom: 640,
      width: 320,
      height: 640,
      toJSON: () => ({}),
    });
    await renderApp();
    await settle(() => tab("Threads").focus());
    const press = (key: string) => settle(() => fireEvent.keyDown(document.activeElement ?? document.body, { key }));

    await press("ArrowRight");
    expect(document.activeElement).toBe(tab("Agents"));
    expect(isSelected("Agents")).toBe(true);
    expect(shownPanel()).toBe(panel("Agents"));

    await press("ArrowRight");
    expect(document.activeElement).toBe(tab("Library"));
    expect(shownPanel()).toBe(panel("Library"));

    await press("ArrowRight");
    expect(document.activeElement).toBe(tab("Threads"));
    expect(isSelected("Threads")).toBe(true);

    await press("ArrowLeft");
    expect(document.activeElement).toBe(tab("Library"));
    expect(isSelected("Library")).toBe(true);
  });

  test("New thread shows only on Threads", async () => {
    await renderApp();
    expect(newThread()).toBeTruthy();

    await settle(() => fireEvent.click(tab("Agents")));
    expect(newThread()).toBeNull();
    await settle(() => fireEvent.click(tab("Library")));
    expect(newThread()).toBeNull();

    await settle(() => fireEvent.click(tab("Threads")));
    expect(newThread()).toBeTruthy();
  });

  test("Esc stops the run only while Threads is shown", async () => {
    const { api } = await renderApp();
    await ask();

    await settle(() => fireEvent.click(tab("Agents")));
    await settle(() => fireEvent.keyDown(document.body, { key: "Escape" }));
    expect(api.cancelRun).not.toHaveBeenCalled();
    // The hidden composer still shows the run as active (no Send flashing in as its tab fades out).
    expect(within(panel("Threads")).getByRole("button", { name: t("composer.stop"), hidden: true })).toBeTruthy();

    await settle(() => fireEvent.click(tab("Threads")));
    expect(screen.getByRole("button", { name: t("composer.stop") })).toBeTruthy();
    await settle(() => fireEvent.keyDown(document.body, { key: "Escape" }));
    expect(api.cancelRun).toHaveBeenCalledWith("run-1");
  });

  test("the Threads tab says a question is waiting", async () => {
    const { feed } = await renderApp();
    await ask("Conform this MSA");
    await settle(() => feed().push([1, askingStep(1)], [2, questionEvent("q1")]));
    expect(screen.getByTestId("question-card")).toBeTruthy();
    expect(tab("Threads")).toBeTruthy();

    await settle(() => fireEvent.click(tab("Agents")));
    expect(screen.getByRole("tab", { name: "Threads, question waiting" })).toBe(screen.getAllByRole("tab")[0]);

    await settle(() => fireEvent.click(tab("Threads, question waiting")));
    expect(isSelected("Threads")).toBe(true);
    await settle(() => fireEvent.click(screen.getByRole("button", { name: t("question.skip") })));
    expect(screen.queryByTestId("question-card")).toBeNull();

    await settle(() => fireEvent.click(tab("Library")));
    expect(tab("Threads")).toBeTruthy();
  });

  test("a question that opens while another tab shows is announced outside the tabs, once", async () => {
    const { feed } = await renderApp();
    const announcer = screen.getByTestId("question-announcer");
    expect(announcer.getAttribute("aria-live")).toBe("polite");
    // The tabs' panels are hidden from assistive technology while another tab shows; this region never is.
    expect(announcer.closest('[role="tabpanel"]')).toBeNull();

    await ask("Conform this MSA");
    await settle(() => fireEvent.click(tab("Agents")));
    await settle(() => feed().push([1, askingStep(2)], [2, questionEvent("q1", { total: 2 })]));
    expect(announcer.textContent).toBe("Counsel has a question for you in Threads.");
    // The round's next question isn't a new announcement.
    await settle(() => feed().push([3, questionEvent("q2", { index: 2, total: 2 })]));
    expect(announcer.textContent).toBe("Counsel has a question for you in Threads.");

    // Threads shows the question card; leaving it again doesn't repeat the announcement.
    await settle(() => fireEvent.click(tab("Threads, question waiting")));
    expect(announcer.textContent).toBe("");
    await settle(() => fireEvent.click(tab("Library")));
    expect(announcer.textContent).toBe("");
  });

  test("a question that opens on Threads isn't announced by the pane: the card says it", async () => {
    const { feed } = await renderApp();
    await ask("Conform this MSA");
    await settle(() => feed().push([1, askingStep(1)], [2, questionEvent("q1")]));
    expect(screen.getByTestId("question-card")).toBeTruthy();
    expect(screen.getByTestId("question-announcer").textContent).toBe("");
  });

  test("the announcement clears when its round ends, and the next round off Threads is announced", async () => {
    const { feed } = await renderApp();
    const announcer = screen.getByTestId("question-announcer");
    await ask("Conform this MSA");
    await settle(() => fireEvent.click(tab("Agents")));
    await settle(() => feed().push([1, askingStep(1)], [2, questionEvent("q1")]));
    expect(announcer.textContent).toBe("Counsel has a question for you in Threads.");
    await settle(() => feed().push([3, completed]));
    expect(announcer.textContent).toBe("");

    await settle(() => fireEvent.click(tab("Threads")));
    await ask("Conform it again");
    await settle(() => fireEvent.click(tab("Library")));
    await settle(() => feed("run-2").push([1, askingStep(1)], [2, questionEvent("q1")]));
    expect(announcer.textContent).toBe("Counsel has a question for you in Threads.");
  });

  test("with reduced motion tab content doesn't slide", async () => {
    await renderApp();
    // A tab's content waits beside the shown one, to slide in from that side.
    expect(panel("Agents").style.transform).toBe("translateX(6px)");
    cleanup();

    vi.stubGlobal("matchMedia", (query: string) => ({
      matches: query === "(prefers-reduced-motion: reduce)",
      media: query,
      addEventListener: () => undefined,
      removeEventListener: () => undefined,
    }));
    await renderApp();
    expect(["", "none"]).toContain(panel("Agents").style.transform);

    await settle(() => fireEvent.click(tab("Agents")));
    expect(["", "none"]).toContain(panel("Agents").style.transform);
    expect(["", "none"]).toContain(panel("Threads").style.transform);
  });
});

describe("matter picker", () => {
  test("the header shows the document's matter", async () => {
    await renderApp(createMemoryDocumentSettings({ "counsel.matter": "northwind" }));
    expect(matterButton("Northwind · Supply MSA")).toBeTruthy();
  });

  test("the matter picker lists No matter and the matters, and saves the choice", async () => {
    const { host } = await renderApp();

    await settle(() => fireEvent.click(matterButton("No matter")));
    expect(screen.getAllByRole("menuitemradio").map((item) => item.textContent)).toEqual([
      "No matter",
      "Northwind · Supply MSA",
      "Harbor Lane · Mutual NDA",
      "Contoso · Logistics services",
    ]);
    expect(matterItem("No matter").getAttribute("aria-checked")).toBe("true");

    await settle(() => fireEvent.click(matterItem("Harbor Lane · Mutual NDA")));
    expect(host.settings.get("counsel.matter")).toBe("harbor-lane");
    expect(screen.queryByRole("menu")).toBeNull();

    await settle(() => fireEvent.click(matterButton("Harbor Lane · Mutual NDA")));
    expect(matterItem("Harbor Lane · Mutual NDA").getAttribute("aria-checked")).toBe("true");
    expect(matterItem("No matter").getAttribute("aria-checked")).toBe("false");
    await settle(() => fireEvent.click(matterItem("No matter")));
    expect(host.settings.get("counsel.matter")).toBeUndefined();
    expect(matterButton("No matter")).toBeTruthy();
    expect(screen.queryByText(t("matter.saveFailed"))).toBeNull();
  });

  test("a failed save keeps the choice and says it isn't saved", async () => {
    const settings = createMemoryDocumentSettings();
    vi.spyOn(settings, "set").mockRejectedValue(new Error("saveAsync failed"));
    await renderApp(settings);

    await pickMatter("No matter", "Harbor Lane · Mutual NDA");

    expect(matterButton("Harbor Lane · Mutual NDA")).toBeTruthy();
    expect(
      screen.getByText("Counsel couldn't save the matter in this document. It applies until you close the document."),
    ).toBeTruthy();
  });
});
