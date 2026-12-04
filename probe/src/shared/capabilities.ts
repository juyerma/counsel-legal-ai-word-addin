import { REQUIREMENT_SETS, isSetSupported } from "../core/office";
import type { Probe } from "../core/types";

/** window.chrome.webview (WebView2) and window.webkit.messageHandlers (WKWebView) are not in lib.dom. */
interface WebviewHints {
  chrome?: { webview?: unknown };
  webkit?: { messageHandlers?: unknown };
}

function themeRecord(): Record<string, unknown> | null {
  try {
    const t = Office.context?.officeTheme;
    if (!t) return null;
    return {
      bodyBackgroundColor: t.bodyBackgroundColor,
      bodyForegroundColor: t.bodyForegroundColor,
      controlBackgroundColor: t.controlBackgroundColor,
      controlForegroundColor: t.controlForegroundColor,
      isDarkTheme: t.isDarkTheme,
      themeId: t.themeId,
    };
  } catch (e) {
    return { error: String(e) };
  }
}

export const capabilitiesProbe: Probe = {
  id: "env.capabilities",
  title: "Host, platform and requirement sets",
  host: "both",
  group: "Environment",
  async run() {
    const w = window as unknown as WebviewHints;
    const diag = Office.context?.diagnostics;
    const sets: Record<string, boolean> = {};
    for (const [name, version] of REQUIREMENT_SETS) sets[`${name} ${version}`] = isSetSupported(name, version);
    const highest = (name: string) =>
      REQUIREMENT_SETS.filter(([n, v]) => n === name && sets[`${n} ${v}`]).map(([, v]) => v).pop() ?? null;
    let iframe: boolean | "unknown";
    try {
      iframe = window.top !== window;
    } catch {
      iframe = "unknown";
    }
    const data = {
      diagnostics: diag ? { host: diag.host, platform: diag.platform, version: diag.version } : null,
      officeTheme: themeRecord(),
      displayLanguage: Office.context?.displayLanguage ?? null,
      contentLanguage: Office.context?.contentLanguage ?? null,
      userAgent: navigator.userAgent,
      webview: {
        webview2: !!w.chrome?.webview,
        wkwebview: !!w.webkit?.messageHandlers,
        iframe,
      },
      highest: {
        WordApi: highest("WordApi"),
        WordApiDesktop: highest("WordApiDesktop"),
        WordApiHiddenDocument: highest("WordApiHiddenDocument"),
        Mailbox: highest("Mailbox"),
        DialogApi: highest("DialogApi"),
      },
      requirementSets: sets,
    };
    const supported = Object.values(sets).filter(Boolean).length;
    return {
      status: "info",
      summary: `${diag?.host ?? "?"} ${diag?.platform ?? "?"} ${diag?.version ?? "?"}; WordApi ${data.highest.WordApi ?? "-"}, WordApiDesktop ${data.highest.WordApiDesktop ?? "-"}, Mailbox ${data.highest.Mailbox ?? "-"}; ${supported}/${REQUIREMENT_SETS.length} sets`,
      data,
    };
  },
};
