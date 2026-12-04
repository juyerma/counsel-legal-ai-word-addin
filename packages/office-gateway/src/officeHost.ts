import type { CapabilityEnv } from "./capabilities";

export type OfficeHostInfo = {
  /** Input for `detectCapabilities`. */
  env: CapabilityEnv;
  theme: "light" | "dark";
};

/**
 * Waits for Office.js, then reads what capability detection and theming need from the given `office` (the global
 * `Office`). In a plain browser `onReady` still resolves, with a null host and possibly no context, so everything
 * is read defensively: an empty host is detected as unsupported.
 */
export async function readOfficeHost(office: typeof Office): Promise<OfficeHostInfo> {
  const info = await office.onReady();
  const context = office.context as Office.Context | undefined;
  return {
    env: {
      // The typings declare numeric enums, but at runtime these are strings such as "Word" and "Mac".
      host: String(info.host ?? ""),
      platform: String(info.platform ?? ""),
      version: context?.diagnostics?.version ?? "",
      isSetSupported: (name, version) => context?.requirements?.isSetSupported(name, version) ?? false,
    },
    theme: context?.officeTheme?.isDarkTheme ? "dark" : "light",
  };
}
