#!/usr/bin/env node
// Aggregates probe result files into a markdown matrix.
// Usage: node scripts/report.mjs [resultsDir]   (default: ./results)
import { promises as fs } from "node:fs";
import path from "node:path";
import { fileURLToPath } from "node:url";

const root = path.resolve(path.dirname(fileURLToPath(import.meta.url)), "..");
const dir = path.resolve(root, process.argv[2] ?? "results");

const CORE = [
  ["word.text.model", "Do Word's getTextRanges tokens match our tokenizer?"],
  ["word.offsets.mapping", "Can {start,end,insert} ops become minimal tracked changes? (A token / B search / C positions)"],
  ["word.ooxml.revisions", "Does OOXML w:ins/w:del become real tracked changes, with author preserved?"],
  ["word.tracking.modes", "Is a write still tracked if we restore the user's mode in the same batch?"],
  ["word.tracking.fingerprintReject", "Can we reject only our own changes and leave the counterparty's?"],
  ["word.batch.partialFailure", "Does a failed sync partially apply earlier writes?"],
  ["word.events.apiWrites", "Do API writes / tracked deletions raise paragraph events?"],
  ["word.events.typing", "Paragraph event cadence while the user types"],
  ["word.ids.stability", "uniqueLocalId across runs / edits / split / merge"],
  ["word.ids.reload", "uniqueLocalId across pane reload / document reopen"],
  ["word.contentControls.locked", "Locked content control detection + write error"],
  ["word.search.limits", "Search limits; does search see hidden/deleted text?"],
  ["word.perf.capture", "Capture cost for 3,000 paragraphs (rich vs lean)"],
  ["net.streaming", "Does fetch-streaming arrive incrementally in this webview?"],
  ["env.webplatform", "Workers, crypto, IndexedDB, Intl.Segmenter, …"],
  ["dialog.roundtrip", "Dialog API messaging and origin"],
  ["outlook.concurrency", "Concurrent Mailbox call limit"],
  ["outlook.compose.selection", "getSelectedDataAsync shape"],
  ["outlook.reply.form", "Reply form path (1.15 base64 / 1.9 / legacy)"],
  ["outlook.itemChanged", "ItemChanged with a pinned pane"],
];

const ORDER = ["env.", "net.", "dialog.", "word.fixtures", "word.", "outlook."];
const rank = (id) => {
  const i = ORDER.findIndex((p) => id.startsWith(p));
  return i < 0 ? ORDER.length : i;
};

const EMOJI = { pass: "✅", fail: "❌", info: "ℹ️", skip: "⏭️", error: "💥" };

const cell = (s, max = 140) => {
  const t = String(s ?? "").replace(/\s+/g, " ").replace(/\|/g, "\\|").trim();
  return t.length > max ? `${t.slice(0, max - 1)}…` : t;
};

async function loadRuns() {
  let names = [];
  try {
    names = (await fs.readdir(dir)).filter((n) => n.endsWith(".json")).sort();
  } catch {
    console.error(`No results directory at ${dir}`);
    process.exit(1);
  }
  const runs = [];
  for (const name of names) {
    try {
      const doc = JSON.parse(await fs.readFile(path.join(dir, name), "utf8"));
      if (!Array.isArray(doc.results)) continue;
      runs.push({ file: name, doc });
    } catch (e) {
      console.warn(`Skipping ${name}: ${e.message}`);
    }
  }
  // The pane saves after every run, and each save holds everything recorded so far, so keep a run's fullest file.
  const latest = new Map();
  for (const run of runs) {
    const key = run.doc.runId ?? run.file;
    const prev = latest.get(key);
    if (!prev || run.doc.results.length >= prev.doc.results.length) latest.set(key, run);
  }
  return [...latest.values()];
}

function columnLabel(run, i) {
  const d = run.doc;
  const sample = d.sample ? " (SAMPLE)" : "";
  return `#${i + 1} ${d.host ?? "?"} ${d.platform ?? "?"} ${d.officeVersion ?? "?"}${sample}`;
}

function resultOf(run, id) {
  return run.doc.results.find((r) => r.id === id);
}

function statusCell(r) {
  if (!r) return "—";
  return `${EMOJI[r.status] ?? r.status} ${cell(r.summary)}`;
}

function offsetsSection(runs) {
  const out = [];
  for (const [i, run] of runs.entries()) {
    const r = resultOf(run, "word.offsets.mapping");
    const rows = r?.data?.results;
    if (!Array.isArray(rows)) continue;
    const cases = [...new Set(rows.map((x) => x.case))];
    out.push(`### ${columnLabel(run, i)}`, "", "| case | A token | B search | C positions |", "|---|---|---|---|");
    for (const c of cases) {
      const cols = ["A", "B", "C"].map((s) => {
        const x = rows.find((y) => y.case === c && y.strategy === s);
        if (!x) return "—";
        if (x.ok === true) {
          const prot = x.protected && x.protected.survived === false ? " ⚠️protected objects changed" : "";
          return `✅ ${x.syncs ?? "?"} syncs, ${x.ms ?? "?"} ms${prot}`;
        }
        const why = x.skipped ?? x.error?.code ?? x.error?.message ?? (x.applied ? "text mismatch" : "failed");
        return `❌ ${cell(why, 60)}`;
      });
      out.push(`| ${c} | ${cols.join(" | ")} |`);
    }
    out.push("");
  }
  return out.length ? ["## Offset mapping detail", "", ...out] : [];
}

function textModelSection(runs) {
  const out = [];
  for (const [i, run] of runs.entries()) {
    const r = resultOf(run, "word.text.model");
    const fx = r?.data?.fixtures;
    if (!Array.isArray(fx)) continue;
    out.push(`### ${columnLabel(run, i)}`, "", "| fixture | tokens match | error |", "|---|---|---|");
    for (const f of fx) {
      const m = f.tokensMatch === true ? "✅" : f.tokensMatch === false ? "❌" : "—";
      out.push(`| ${cell(f.key)} | ${m} | ${cell(f.error?.code ?? f.error?.message ?? "")} |`);
    }
    out.push("");
  }
  return out.length ? ["## Text model detail", "", ...out] : [];
}

async function main() {
  const runs = await loadRuns();
  if (!runs.length) {
    console.error(`No result files in ${dir}`);
    process.exit(1);
  }
  const labels = runs.map(columnLabel);
  const ids = [...new Set(runs.flatMap((r) => r.doc.results.map((x) => x.id)))].sort(
    (a, b) => rank(a) - rank(b) || a.localeCompare(b),
  );

  const lines = [];
  lines.push("# Counsel probe report", "");
  lines.push(`Generated ${new Date().toISOString()} from ${runs.length} run(s) in \`${path.relative(root, dir) || "."}\`.`, "");
  if (runs.some((r) => r.doc.sample)) lines.push("> ⚠️ Includes SAMPLE data — not real platform results.", "");

  lines.push("## Runs", "", "| # | host | platform | Office version | started | file |", "|---|---|---|---|---|---|");
  runs.forEach((r, i) => {
    const d = r.doc;
    lines.push(`| ${i + 1} | ${cell(d.host)} | ${cell(d.platform)} | ${cell(d.officeVersion)} | ${cell(d.startedAt)} | ${cell(r.file)} |`);
  });
  lines.push("");

  lines.push("## Key questions", "", `| question | ${labels.join(" | ")} |`, `|---|${labels.map(() => "---").join("|")}|`);
  for (const [id, q] of CORE) {
    if (!runs.some((r) => resultOf(r, id))) continue;
    lines.push(`| **${q}** <br>\`${id}\` | ${runs.map((r) => statusCell(resultOf(r, id))).join(" | ")} |`);
  }
  lines.push("");

  lines.push("## All probes", "", `| probe | ${labels.join(" | ")} |`, `|---|${labels.map(() => "---").join("|")}|`);
  for (const id of ids) lines.push(`| \`${id}\` | ${runs.map((r) => statusCell(resultOf(r, id))).join(" | ")} |`);
  lines.push("");

  lines.push(...offsetsSection(runs), ...textModelSection(runs));

  lines.push("## Run details", "");
  runs.forEach((r, i) => {
    lines.push(`<details><summary>${labels[i]} — ${r.file}</summary>`, "");
    const sets = Object.entries(r.doc.requirementSets ?? {}).filter(([, v]) => v).map(([k]) => k);
    lines.push(`**Supported sets:** ${sets.join(", ") || "none recorded"}`, "", `**User agent:** \`${cell(r.doc.userAgent, 300)}\``, "");
    for (const res of r.doc.results) {
      lines.push(`#### ${EMOJI[res.status] ?? ""} ${res.id} (${res.ms ?? "?"} ms)`, "", cell(res.summary, 400), "");
      if (res.error) lines.push("```json", JSON.stringify(res.error, null, 2), "```", "");
      lines.push("```json", JSON.stringify(res.data, null, 2)?.slice(0, 20_000) ?? "null", "```", "");
    }
    lines.push("</details>", "");
  });

  const outFile = path.join(dir, "REPORT.md");
  await fs.writeFile(outFile, lines.join("\n"), "utf8");
  console.log(`Wrote ${path.relative(process.cwd(), outFile)} (${runs.length} run(s), ${ids.length} probe(s))`);
}

main().catch((e) => {
  console.error(e);
  process.exit(1);
});
