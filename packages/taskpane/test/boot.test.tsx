import { encodeSseEvent, type RunEvent } from "@counsel/shared";
import { cleanup, fireEvent, render, screen, waitFor, within } from "@testing-library/react";
import { afterEach, beforeEach, describe, expect, it, vi } from "vitest";
import { BootGate } from "../src/app/BootGate";
import { bootHost, loadServiceConfig, type HostContext } from "../src/boot/boot";
import { t } from "../src/strings/t";
import { memoryStore } from "./threadHarness";

type OfficeStub = {
  onReady(): Promise<{ host: string | null; platform: string | null }>;
  context: {
    diagnostics: { version: string };
    requirements: { isSetSupported(name: string, version: string): boolean };
    officeTheme?: { isDarkTheme: boolean };
    document?: { settings: { get(name: string): unknown }; url?: string };
  };
};

const testWindow = window as unknown as { Office?: OfficeStub };

const PAYMENT_45 = "Customer shall pay each invoice within forty-five (45) days of receipt.";

/** A `Storage` that keeps its values in memory. */
function workingStorage(): Storage {
  const values = new Map<string, string>();
  return {
    get length() {
      return values.size;
    },
    clear: () => values.clear(),
    getItem: (key) => values.get(key) ?? null,
    key: (index) => [...values.keys()][index] ?? null,
    removeItem: (key) => void values.delete(key),
    setItem: (key, value) => void values.set(key, value),
  };
}

function installOffice(host: string, supported: (name: string, version: string) => boolean): void {
  testWindow.Office = {
    onReady: () => Promise.resolve({ host, platform: "Mac" }),
    context: { diagnostics: { version: "16.0.1" }, requirements: { isSetSupported: supported } },
  };
}

function setSearch(search: string): void {
  window.history.replaceState(null, "", `/word.html${search}`);
}

/** A `/config.json` fetch whose status the test can flip. */
function configFetch(initialStatus: number) {
  const state = { status: initialStatus };
  const fetchImpl = vi.fn((input: RequestInfo | URL) => {
    if (input !== "/config.json") return Promise.reject(new Error("unexpected request"));
    if (state.status !== 200) return Promise.resolve(new Response("", { status: state.status }));
    return Promise.resolve(Response.json({ apiBase: "/api/v1", devToken: "tok" }));
  });
  return { state, fetchImpl: fetchImpl as unknown as typeof fetch, calls: fetchImpl.mock.calls };
}

// The pane keeps agent prefs in local storage; under Node 25, Vitest's global one is Node's own, which warns. Without
// one the pane keeps them in memory. Fake mode saves its document in session storage: without one it keeps it in
// memory for the one boot, so tests don't share it.
beforeEach(() => {
  vi.stubGlobal("localStorage", undefined);
  vi.stubGlobal("sessionStorage", undefined);
});

afterEach(() => {
  cleanup();
  vi.unstubAllGlobals();
  delete testWindow.Office;
  delete window.__counselFake;
  setSearch("");
});

describe("bootHost", () => {
  it("uses the fake document when ?fake=1, even inside Office", async () => {
    installOffice("Word", () => true);
    setSearch("?fake=1");

    const host = await bootHost(window);

    expect(host.mode).toBe("fake");
    expect(window.__counselFake).toBe(host.document);
    expect(host.editor).toBe(host.document);
    expect(window.__counselFake?.paragraphText("nw-payment")).toContain("thirty (30) days");
    expect(host.caps).toMatchObject({
      host: "word",
      minimumMet: true,
      word: { getTextOptions: true, highlight: true, annotations: true, positions: false },
    });
    expect((await host.document.captureSnapshot()).paragraphs[0]?.pid).toBe("nw-01");
  });

  it("?doc=nda boots the Mutual NDA in fake mode", async () => {
    setSearch("?fake=1&doc=nda");

    const host = await bootHost(window);

    expect((await host.document.captureSnapshot()).paragraphs[0]?.pid).toBe("nda-01");
    expect(window.__counselFake?.paragraphText("nda-15")).toContain("two (2) years");
  });

  it("any other ?doc= boots the Northwind MSA in fake mode", async () => {
    setSearch("?fake=1&doc=lease");

    const host = await bootHost(window);

    expect((await host.document.captureSnapshot()).paragraphs[0]?.pid).toBe("nw-01");
  });

  it("keeps document settings in the fake document in fake mode", async () => {
    setSearch("?fake=1");
    const host = await bootHost(window);

    expect(host.settings.get("counsel.matter")).toBeUndefined();
    await host.settings.set("counsel.matter", "harbor-lane");
    expect(host.settings.get("counsel.matter")).toBe("harbor-lane");
  });

  it("fake mode restores the saved document after a reload", async () => {
    setSearch("?fake=1");
    const session = memoryStore();
    await bootHost(window, session);
    window.__counselFake?.replaceText("nw-payment", PAYMENT_45);

    const reloaded = await bootHost(window, session);

    expect(window.__counselFake).toBe(reloaded.document);
    expect(window.__counselFake?.paragraphText("nw-payment")).toBe(PAYMENT_45);
    // Each sample keeps its own document.
    setSearch("?fake=1&doc=nda");
    await bootHost(window, session);
    expect(window.__counselFake?.paragraphText("nda-15")).toContain("two (2) years");
  });

  it("?fresh=1 starts from the fixture", async () => {
    setSearch("?fake=1");
    const session = memoryStore();
    await bootHost(window, session);
    window.__counselFake?.replaceText("nw-payment", PAYMENT_45);

    setSearch("?fake=1&fresh=1");
    await bootHost(window, session);
    expect(window.__counselFake?.paragraphText("nw-payment")).toContain("thirty (30) days");

    // The edit is gone for good: a later reload opens the fixture too.
    setSearch("?fake=1");
    await bootHost(window, session);
    expect(window.__counselFake?.paragraphText("nw-payment")).toContain("thirty (30) days");
  });

  it("fake settings survive a reload", async () => {
    setSearch("?fake=1");
    const session = memoryStore();
    await (await bootHost(window, session)).settings.set("counsel.matter", "harbor-lane");

    const reloaded = await bootHost(window, session);

    expect(reloaded.settings.get("counsel.matter")).toBe("harbor-lane");
  });

  it("keeps the fake document in the page's session storage", async () => {
    vi.stubGlobal("sessionStorage", workingStorage());
    setSearch("?fake=1");
    await bootHost(window);
    window.__counselFake?.replaceText("nw-payment", PAYMENT_45);

    await bootHost(window);

    expect(window.__counselFake?.paragraphText("nw-payment")).toBe(PAYMENT_45);
  });

  it("a saved document that can't be read opens the fixture", async () => {
    setSearch("?fake=1");
    const session = memoryStore();
    session.set("counsel.fake.northwind", JSON.stringify({ paragraphs: "not a list" }));

    await bootHost(window, session);

    expect(window.__counselFake?.paragraphText("nw-payment")).toContain("thirty (30) days");
  });

  it("without ?fake=1 and Office.js, fails with boot.officeNotLoaded and never boots the fake", async () => {
    await expect(bootHost(window)).rejects.toMatchObject({
      name: "CounselError",
      userMessageKey: "boot.officeNotLoaded",
    });
    expect(window.__counselFake).toBeUndefined();
  });

  it("uses Office when Office is loaded", async () => {
    installOffice("Word", (name, version) => name === "WordApi" && ["1.6", "1.7"].includes(version));
    testWindow.Office!.context.document = {
      settings: { get: (name) => (name === "counsel.matter" ? "harbor-lane" : null) },
      url: "https://contoso.sharepoint.com/sites/legal/Northwind MSA.docx",
    };

    const host = await bootHost(window);

    expect(host.mode).toBe("office");
    expect(host.caps).toMatchObject({ host: "word", platform: "Mac", build: "16.0.1", minimumMet: true });
    expect(host.caps.word?.highlight).toBe(false);
    expect(host.settings.get("counsel.matter")).toBe("harbor-lane");
    expect(host.documentUrl).toBe("https://contoso.sharepoint.com/sites/legal/Northwind MSA.docx");
    expect(window.__counselFake).toBeUndefined();
  });

  it("a document that was never saved has no URL, nor has the fake document", async () => {
    installOffice("Word", () => true);
    testWindow.Office!.context.document = { settings: { get: () => null }, url: "" };
    expect((await bootHost(window)).documentUrl).toBeUndefined();

    setSearch("?fake=1");
    expect((await bootHost(window)).documentUrl).toBeUndefined();
  });
});

describe("loadServiceConfig", () => {
  it("returns the API base and dev token", async () => {
    const { fetchImpl } = configFetch(200);

    await expect(loadServiceConfig(fetchImpl)).resolves.toEqual({ apiBase: "/api/v1", devToken: "tok" });
  });

  it("throws a network CounselError when the request fails", async () => {
    const fetchImpl = (() => Promise.reject(new TypeError("Failed to fetch"))) as unknown as typeof fetch;

    await expect(loadServiceConfig(fetchImpl)).rejects.toMatchObject({
      name: "CounselError",
      kind: "network",
      userMessageKey: "boot.serviceUnavailable",
    });
  });
});

describe("BootGate", () => {
  it("boot reports service unavailable and recovers on retry", async () => {
    setSearch("?fake=1");
    const config = configFetch(404);
    render(<BootGate boot={() => bootHost(window)} loadConfig={() => loadServiceConfig(config.fetchImpl)} />);

    expect(await screen.findByText(t("boot.serviceUnavailable"))).toBeTruthy();
    expect(screen.queryByRole("heading", { name: t("app.title") })).toBeNull();

    config.state.status = 200;
    fireEvent.click(screen.getByRole("button", { name: t("boot.retry") }));

    expect(await screen.findByRole("heading", { name: t("app.title") })).toBeTruthy();
    expect(screen.queryByText(t("boot.serviceUnavailable"))).toBeNull();
    expect(config.calls).toHaveLength(2);
  });

  it("a failed host boot shows office.generic and Retry boots again", async () => {
    setSearch("?fake=1");
    const config = configFetch(200);
    const boot = vi
      .fn<() => Promise<HostContext>>()
      .mockRejectedValueOnce(new Error("onReady failed"))
      .mockImplementation(() => bootHost(window));
    render(<BootGate boot={boot} loadConfig={() => loadServiceConfig(config.fetchImpl)} />);

    expect(await screen.findByText(t("office.generic"))).toBeTruthy();
    fireEvent.click(screen.getByRole("button", { name: t("boot.retry") }));

    expect(await screen.findByRole("heading", { name: t("app.title") })).toBeTruthy();
    expect(boot).toHaveBeenCalledTimes(2);
  });

  it("Office.js not loaded blocks the pane with boot.officeNotLoaded; Retry reloads the pane", async () => {
    const config = configFetch(200);
    const reload = vi.fn();
    render(
      <BootGate boot={() => bootHost(window)} loadConfig={() => loadServiceConfig(config.fetchImpl)} reload={reload} />,
    );

    expect(await screen.findByText(t("boot.officeNotLoaded"))).toBeTruthy();
    expect(screen.queryByRole("heading", { name: t("app.title") })).toBeNull();
    expect(config.calls).toHaveLength(0);

    fireEvent.click(screen.getByRole("button", { name: t("boot.retry") }));
    expect(reload).toHaveBeenCalledTimes(1);
  });

  it("unsupported host message when host is Excel", async () => {
    installOffice("Excel", () => true);
    const config = configFetch(200);
    render(<BootGate boot={() => bootHost(window)} loadConfig={() => loadServiceConfig(config.fetchImpl)} />);

    expect(await screen.findByText(t("boot.unsupportedHost"))).toBeTruthy();
    expect(screen.queryByRole("button", { name: t("boot.retry") })).toBeNull();
  });

  it("update-office message when WordApi 1.6 is missing", async () => {
    installOffice("Word", (name, version) => name === "WordApi" && version === "1.5");
    const config = configFetch(200);
    render(<BootGate boot={() => bootHost(window)} loadConfig={() => loadServiceConfig(config.fetchImpl)} />);

    expect(await screen.findByText(t("boot.updateOffice"))).toBeTruthy();
    expect(screen.queryByRole("heading", { name: t("app.title") })).toBeNull();
  });

  it("themes every state with the editorial tokens, dark when Office is dark", async () => {
    installOffice("Excel", () => true);
    testWindow.Office!.context.officeTheme = { isDarkTheme: true };
    const config = configFetch(200);
    render(<BootGate boot={() => bootHost(window)} loadConfig={() => loadServiceConfig(config.fetchImpl)} />);

    const themed = () => document.querySelector<HTMLElement>("[data-theme]");
    expect(themed()?.dataset.theme).toBe("light");
    expect(themed()?.style.getPropertyValue("--c-bg")).toBe("#FAF9F7");

    expect(await screen.findByText(t("boot.unsupportedHost"))).toBeTruthy();
    expect(themed()?.dataset.theme).toBe("dark");
    expect(themed()?.style.getPropertyValue("--c-bg")).toBe("#1B1A18");
  });
});

describe("BootGate service lost", () => {
  const completed: RunEvent = { type: "run.completed", stats: { toolCalls: 0, citations: 0, edits: 0, findings: 0 } };
  const apiError = (status: number, code: string) =>
    Response.json({ code, message: "Server-side detail", correlationId: "corr-1" }, { status });

  /** The agent: it accepts only `accepted.token` (a restart changes it), and its runs complete at once. */
  function agent(accepted: { token: string }) {
    let runs = 0;
    return vi.fn<typeof fetch>((input, init) => {
      if (new Headers(init?.headers).get("authorization") !== `Bearer ${accepted.token}`) {
        return Promise.resolve(apiError(401, "unauthenticated"));
      }
      if (input === "/api/v1/runs") return Promise.resolve(Response.json({ runId: `run-${++runs}` }));
      if (typeof input === "string" && /^\/api\/v1\/runs\/run-\d+\/events$/.test(input)) {
        return Promise.resolve(
          new Response(encodeSseEvent(1, completed), { headers: { "content-type": "text/event-stream" } }),
        );
      }
      return Promise.resolve(apiError(404, "protocol_error"));
    });
  }

  async function askQuestion(question: string): Promise<void> {
    fireEvent.change(await screen.findByRole("textbox", { name: t("composer.label") }), {
      target: { value: question },
    });
    fireEvent.click(screen.getByRole("button", { name: t("composer.send") }));
  }

  const sendButton = () => screen.getByRole<HTMLButtonElement>("button", { name: t("composer.send") });

  it("a run the restarted agent rejects keeps the thread; Retry loads a fresh token and Send works again", async () => {
    setSearch("?fake=1");
    const accepted = { token: "tok-1" };
    vi.stubGlobal("fetch", agent(accepted));
    const tokens = ["tok-1", "tok-2"];
    const loadConfig = vi.fn(() => Promise.resolve({ apiBase: "/api/v1", devToken: tokens.shift() ?? "" }));
    render(<BootGate boot={() => bootHost(window)} loadConfig={loadConfig} />);

    await askQuestion("What is the term?");
    expect(await screen.findByText(t("ask.ready"))).toBeTruthy();

    accepted.token = "tok-2";
    await askQuestion("And the renewal?");

    expect(await screen.findByText(t("boot.serviceUnavailable"))).toBeTruthy();
    expect(screen.getAllByTestId("run")).toHaveLength(2);
    expect(within(screen.getAllByTestId("run")[0]!).getByText("What is the term?")).toBeTruthy();
    fireEvent.change(screen.getByRole("textbox", { name: t("composer.label") }), { target: { value: "Again?" } });
    expect(sendButton().disabled).toBe(true);

    fireEvent.click(screen.getByRole("button", { name: t("boot.retry") }));

    await waitFor(() => expect(screen.queryByText(t("boot.serviceUnavailable"))).toBeNull());
    expect(loadConfig).toHaveBeenCalledTimes(2);
    expect(screen.getAllByTestId("run")).toHaveLength(2);
    fireEvent.click(sendButton());
    await waitFor(() => expect(screen.getAllByTestId("run")).toHaveLength(3));
    await waitFor(() => expect(screen.getByRole("status").textContent).toBe(t("ask.ready")));
  });
});

describe("BootGate mock scenario", () => {
  /** Boots a host in `mode`, asks a question, and returns the `x-mock-scenario` header the run was created with. */
  async function scenarioHeaderFor(mode: HostContext["mode"]): Promise<string | null> {
    setSearch("?fake=1");
    const host: HostContext = { ...(await bootHost(window)), mode };
    const fetchMock = vi.fn<typeof fetch>(() => Promise.resolve(new Response("", { status: 503 })));
    vi.stubGlobal("fetch", fetchMock);
    render(
      <BootGate
        boot={() => Promise.resolve(host)}
        loadConfig={() => Promise.resolve({ apiBase: "/api/v1", devToken: "tok" })}
        scenario="error"
      />,
    );

    fireEvent.change(await screen.findByRole("textbox", { name: t("composer.label") }), {
      target: { value: "What is the term?" },
    });
    fireEvent.click(screen.getByRole("button", { name: t("composer.send") }));

    const createRun = await waitFor(() => {
      const call = fetchMock.mock.calls.find(([input]) => input === "/api/v1/runs");
      expect(call).toBeDefined();
      return call;
    });
    return new Headers(createRun?.[1]?.headers).get("x-mock-scenario");
  }

  it("sends the scenario with runs in fake mode", async () => {
    expect(await scenarioHeaderFor("fake")).toBe("error");
  });

  it("never sends the scenario in Office mode", async () => {
    expect(await scenarioHeaderFor("office")).toBeNull();
  });
});
