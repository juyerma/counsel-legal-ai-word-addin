import "../styles.css";
import { withTimeout } from "./errors";
import { officeInfo } from "./office";
import { mountApp, type AppOptions } from "./ui";

export async function boot(opts: Omit<AppOptions, "info" | "inOffice">): Promise<void> {
  let inOffice = false;
  if (typeof Office !== "undefined") {
    try {
      const ready = await withTimeout(Office.onReady(), 15_000, "Office.onReady");
      inOffice = ready.host !== null && ready.host !== undefined;
    } catch {
      inOffice = false;
    }
  }
  if (typeof OfficeExtension !== "undefined" && OfficeExtension.config) {
    // Adds statement/surroundingStatements to OfficeExtension.Error.debugInfo.
    OfficeExtension.config.extendedErrorLogging = true;
  }
  mountApp({ ...opts, info: officeInfo(opts.host), inOffice });
}
