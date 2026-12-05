import { copyText, downloadJson, ResultsStore, saveToServer } from "./results";
import { missingRequirements, runProbe, type RunnerHooks } from "./runner";
import type { OfficeInfo } from "./office";
import type { HostKind, Probe, ProbeResult, ProbeStatus } from "./types";

export interface AppOptions {
  host: HostKind;
  title: string;
  probes: Probe[];
  info: OfficeInfo;
  inOffice: boolean;
  warning?: string;
  notes?: string[];
}

type Child = Node | string | null | undefined | false;

function h<K extends keyof HTMLElementTagNameMap>(
  tag: K,
  attrs: Record<string, string> = {},
  ...children: Child[]
): HTMLElementTagNameMap[K] {
  const el = document.createElement(tag);
  for (const [k, v] of Object.entries(attrs)) {
    if (k === "class") el.className = v;
    else el.setAttribute(k, v);
  }
  for (const c of children) if (c !== null && c !== undefined && c !== false) el.append(c);
  return el;
}

const STATUS_LABEL: Record<ProbeStatus, string> = { pass: "pass", fail: "fail", info: "info", skip: "skip", error: "error" };

interface Row {
  probe: Probe;
  checkbox: HTMLInputElement;
  runButton: HTMLButtonElement;
  status: HTMLElement;
  result: HTMLElement;
}

export function mountApp(opts: AppOptions): void {
  const store = new ResultsStore(opts.host);
  const rows = new Map<string, Row>();
  let running = false;
  let cancelRequested = false;

  const statusLine = h("div", { class: "statusline" }, "Ready.");
  const setStatus = (msg: string) => (statusLine.textContent = msg);

  // ----- header
  const meta = h(
    "div",
    { class: "meta" },
    `${opts.info.host} · ${opts.info.platform} · ${opts.info.officeVersion} · run ${store.runId.slice(0, 8)}`,
  );
  const header = h(
    "header",
    { class: "hdr" },
    h("h1", {}, opts.title),
    meta,
    !opts.inOffice && h("div", { class: "banner error" }, "Office host not detected — open this page from the sideloaded add-in."),
    opts.warning ? h("div", { class: "banner warn" }, opts.warning) : null,
    ...(opts.notes ?? []).map((n) => h("div", { class: "note" }, n)),
  );

  // ----- prompt panel (interactive probes)
  const promptTitle = h("div", { class: "prompt-title" });
  const promptText = h("div", { class: "prompt-text" });
  const promptStart = h("button", { class: "primary" }, "Start");
  const promptSkip = h("button", {}, "Skip");
  const promptCountdown = h("span", { class: "countdown" });
  const promptPanel = h(
    "section",
    { class: "prompt hidden", role: "dialog" },
    promptTitle,
    promptText,
    h("div", { class: "prompt-actions" }, promptStart, promptSkip, promptCountdown),
  );

  const prompt: RunnerHooks["prompt"] = (probe, instructions, { timeoutMs, startLabel }) =>
    new Promise<boolean>((resolve) => {
      promptTitle.textContent = probe.title;
      promptText.textContent = instructions;
      promptStart.textContent = startLabel;
      promptPanel.classList.remove("hidden");
      promptPanel.scrollIntoView({ block: "nearest" });
      const end = Date.now() + timeoutMs;
      const tick = () => (promptCountdown.textContent = `auto-skip in ${Math.max(0, Math.ceil((end - Date.now()) / 1000))} s`);
      tick();
      const interval = setInterval(tick, 1000);
      const timer = setTimeout(() => finish(false), timeoutMs);
      function finish(value: boolean) {
        clearInterval(interval);
        clearTimeout(timer);
        promptStart.onclick = null;
        promptSkip.onclick = null;
        promptPanel.classList.add("hidden");
        resolve(value);
      }
      promptStart.onclick = () => finish(true);
      promptSkip.onclick = () => finish(false);
    });

  // ----- results rendering
  function renderResult(row: Row, r: ProbeResult) {
    const json = JSON.stringify({ data: r.data, error: r.error }, null, 2);
    row.result.replaceChildren(
      h("span", { class: `chip ${r.status}` }, STATUS_LABEL[r.status]),
      h("span", { class: "summary" }, r.summary),
      h("span", { class: "ms" }, `${r.ms} ms`),
      h("details", {}, h("summary", {}, "data"), h("pre", {}, json)),
    );
    row.status.textContent = "";
  }

  const hooks: RunnerHooks = {
    onStart: (probe) => {
      const row = rows.get(probe.id);
      if (row) {
        row.status.textContent = "running…";
        row.result.replaceChildren();
      }
      setStatus(`Running ${probe.id}…`);
    },
    onStatus: (probe, message) => {
      const row = rows.get(probe.id);
      if (row) row.status.textContent = message;
    },
    onFinish: (probe, result) => {
      store.record(result);
      const row = rows.get(probe.id);
      if (row) renderResult(row, result);
    },
    prompt,
  };

  /** Saves after every run so closing the pane (e.g. for word.ids.reload) can't lose results. */
  async function autoSave(prefix: string) {
    setStatus(`${prefix} Saving…`);
    try {
      const file = await saveToServer(store.toDoc());
      setStatus(`${prefix} Saved results/${file}`);
    } catch (e) {
      setStatus(`${prefix} Auto-save failed (${e instanceof Error ? e.message : String(e)}): use Copy JSON.`);
    }
  }

  async function runList(list: Probe[]) {
    if (running) return;
    running = true;
    cancelRequested = false;
    setBusy(true);
    let done = 0;
    try {
      for (const probe of list) {
        if (cancelRequested) {
          if (done > 0) await autoSave(`Stopped after ${done} probe(s).`);
          else setStatus("Stopped after 0 probe(s).");
          return;
        }
        await runProbe(probe, opts.host, hooks);
        done++;
      }
      await autoSave(`Finished ${done} probe(s). ${store.size} result(s) recorded.`);
    } finally {
      running = false;
      setBusy(false);
    }
  }

  // ----- toolbar
  const btnAuto = h("button", { class: "primary" }, "Run all automatic");
  const btnSelected = h("button", {}, "Run selected");
  const btnStop = h("button", {}, "Stop after current");
  const btnSave = h("button", {}, "Save to server");
  const btnCopy = h("button", {}, "Copy JSON");
  const btnDownload = h("button", {}, "Download JSON");
  const btnAll = h("button", { class: "link" }, "check all");
  const btnNone = h("button", { class: "link" }, "check none");

  function setBusy(busy: boolean) {
    for (const b of [btnAuto, btnSelected]) b.disabled = busy;
    for (const row of rows.values()) row.runButton.disabled = busy;
    btnStop.disabled = !busy;
  }

  btnAuto.onclick = () => {
    const list = opts.probes.filter((p) => !p.interactive && !p.manual && (!p.heavy || rows.get(p.id)?.checkbox.checked));
    void runList(list);
  };
  btnSelected.onclick = () => void runList(opts.probes.filter((p) => rows.get(p.id)?.checkbox.checked));
  btnStop.onclick = () => {
    cancelRequested = true;
    setStatus("Will stop after the current probe…");
  };
  btnSave.onclick = async () => {
    try {
      setStatus("Saving…");
      const file = await saveToServer(store.toDoc());
      setStatus(`Saved results/${file}`);
    } catch (e) {
      setStatus(`Save failed: ${e instanceof Error ? e.message : String(e)}`);
    }
  };
  btnCopy.onclick = async () => {
    try {
      const how = await copyText(JSON.stringify(store.toDoc(), null, 2));
      setStatus(`Copied results JSON (${how}).`);
    } catch (e) {
      setStatus(`Copy failed: ${e instanceof Error ? e.message : String(e)}`);
    }
  };
  btnDownload.onclick = () => {
    try {
      downloadJson(store.toDoc());
      setStatus("Download triggered (may be ignored inside desktop webviews).");
    } catch (e) {
      setStatus(`Download failed: ${e instanceof Error ? e.message : String(e)}`);
    }
  };
  btnAll.onclick = () => rows.forEach((r) => (r.checkbox.checked = true));
  btnNone.onclick = () => rows.forEach((r) => (r.checkbox.checked = false));

  const toolbar = h(
    "section",
    { class: "toolbar" },
    h("div", { class: "row" }, btnAuto, btnSelected, btnStop),
    h("div", { class: "row" }, btnSave, btnCopy, btnDownload),
    statusLine,
  );

  // ----- probe list
  const groups = new Map<string, Probe[]>();
  for (const p of opts.probes) groups.set(p.group, [...(groups.get(p.group) ?? []), p]);
  const list = h("section", { class: "probes" }, h("div", { class: "checks" }, btnAll, btnNone));
  for (const [group, probes] of groups) {
    list.append(h("h2", {}, group));
    for (const probe of probes) {
      const checkbox = h("input", { type: "checkbox" });
      checkbox.checked = !probe.heavy && !probe.manual;
      const runButton = h("button", { class: "small", title: "Run only this probe" }, "Run");
      const missing = missingRequirements(probe);
      const badges = h(
        "span",
        { class: "badges" },
        probe.interactive && h("span", { class: "badge interactive" }, "interactive"),
        probe.heavy && h("span", { class: "badge heavy" }, "heavy"),
        probe.manual && h("span", { class: "badge manual" }, "manual"),
        missing.length > 0 && h("span", { class: "badge missing", title: missing.join(", ") }, `needs ${missing[0]}`),
      );
      const status = h("div", { class: "pstatus" });
      const result = h("div", { class: "result" });
      const row: Row = { probe, checkbox, runButton, status, result };
      rows.set(probe.id, row);
      runButton.onclick = () => void runList([probe]);
      list.append(
        h(
          "div",
          { class: "probe", "data-id": probe.id },
          h("div", { class: "probe-head" }, h("label", {}, checkbox, h("span", { class: "title" }, probe.title)), runButton),
          h("div", { class: "probe-sub" }, h("code", {}, probe.id), badges),
          probe.description && h("div", { class: "desc" }, probe.description),
          probe.interactive && h("div", { class: "instructions" }, probe.interactive.instructions),
          status,
          result,
        ),
      );
    }
  }

  setBusy(false);
  const app = document.getElementById("app") ?? document.body;
  app.replaceChildren(header, toolbar, promptPanel, list);
}
