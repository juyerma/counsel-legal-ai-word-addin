/** Office's way to open a page in the browser, when this host has it. */
function officeOpener(): ((url: string) => void) | undefined {
  try {
    const context = (globalThis as { Office?: typeof Office }).Office?.context;
    const ui = context?.ui as Partial<Office.UI> | undefined;
    if (typeof ui?.openBrowserWindow !== "function") return undefined;
    if (context?.requirements?.isSetSupported("OpenBrowserWindowApi", "1.1") === false) return undefined;
    return (url) => ui.openBrowserWindow?.(url);
  } catch {
    // Office.js not ready, or outside Office.
    return undefined;
  }
}

/**
 * Opens `url` in the lawyer's browser: inside Office with `Office.context.ui.openBrowserWindow`, as a link opened from
 * the pane can be blocked there or open inside it; elsewhere in a new tab that can't reach this page. Only web pages
 * (http and https) open.
 */
export function openInBrowser(url: string): void {
  let protocol: string;
  try {
    protocol = new URL(url).protocol;
  } catch {
    return;
  }
  if (protocol !== "https:" && protocol !== "http:") return;
  const open = officeOpener();
  if (open !== undefined) {
    try {
      open(url);
      return;
    } catch {
      // The host refused: a new tab is all that is left.
    }
  }
  window.open(url, "_blank", "noopener");
}
