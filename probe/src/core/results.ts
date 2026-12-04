import { officeInfo, requirementSetMatrix } from "./office";
import { PROBE_VERSION, type HostKind, type ProbeResult, type ResultsDoc } from "./types";

function newRunId(): string {
  if (typeof crypto !== "undefined" && typeof crypto.randomUUID === "function") return crypto.randomUUID();
  const bytes = new Uint8Array(16);
  crypto.getRandomValues(bytes);
  return Array.from(bytes, (b) => b.toString(16).padStart(2, "0")).join("");
}

export class ResultsStore {
  readonly runId = newRunId();
  private startedAt: string | null = null;
  private finishedAt: string | null = null;
  private readonly byId = new Map<string, ProbeResult>();

  constructor(private readonly host: HostKind) {}

  record(result: ProbeResult): void {
    this.startedAt ??= result.startedAt;
    this.finishedAt = new Date().toISOString();
    // Re-running a probe replaces its previous result but keeps the original order.
    this.byId.delete(result.id);
    this.byId.set(result.id, result);
  }

  get size(): number {
    return this.byId.size;
  }

  toDoc(): ResultsDoc {
    const info = officeInfo(this.host);
    const now = new Date().toISOString();
    return {
      schema: 1,
      probeVersion: PROBE_VERSION,
      runId: this.runId,
      startedAt: this.startedAt ?? now,
      finishedAt: this.finishedAt ?? now,
      host: info.host,
      platform: info.platform,
      officeVersion: info.officeVersion,
      userAgent: navigator.userAgent,
      requirementSets: requirementSetMatrix(),
      results: [...this.byId.values()],
    };
  }
}

export async function saveToServer(doc: ResultsDoc): Promise<string> {
  const res = await fetch("/api/results", {
    method: "POST",
    headers: { "content-type": "application/json" },
    body: JSON.stringify(doc),
  });
  const body = (await res.json()) as { ok?: boolean; file?: string; error?: string };
  if (!res.ok || !body.ok) throw new Error(body.error ?? `HTTP ${res.status}`);
  return body.file ?? "(unknown file)";
}

/** navigator.clipboard is often blocked in WKWebView / iframes, so fall back to execCommand. */
export async function copyText(text: string): Promise<"clipboard" | "execCommand"> {
  try {
    if (navigator.clipboard?.writeText) {
      await navigator.clipboard.writeText(text);
      return "clipboard";
    }
  } catch {
    // fall through to the textarea fallback
  }
  const ta = document.createElement("textarea");
  ta.value = text;
  ta.setAttribute("readonly", "");
  ta.style.position = "fixed";
  ta.style.top = "-1000px";
  document.body.appendChild(ta);
  ta.select();
  ta.setSelectionRange(0, text.length);
  try {
    // execCommand is deprecated but is the only fallback that works in some Office webviews.
    const ok = document.execCommand("copy");
    if (!ok) throw new Error("execCommand('copy') returned false");
    return "execCommand";
  } finally {
    ta.remove();
  }
}

export function downloadJson(doc: ResultsDoc): void {
  const blob = new Blob([JSON.stringify(doc, null, 2)], { type: "application/json" });
  const url = URL.createObjectURL(blob);
  const a = document.createElement("a");
  a.href = url;
  a.download = `${doc.host}-${doc.platform}-${doc.officeVersion}-${doc.runId.slice(0, 8)}.json`.replace(/[^A-Za-z0-9._-]+/g, "_");
  document.body.appendChild(a);
  a.click();
  a.remove();
  setTimeout(() => URL.revokeObjectURL(url), 10_000);
}
