import {
  CounselError,
  createFakeWordDocument,
  createOfficeWordDocument,
  detectCapabilities,
  mutualNda,
  WriteQueue,
  type Capabilities,
  type CapabilityEnv,
  type FakeWordDocument,
  type WordDocumentPort,
} from "@counsel/office-gateway";
import { z } from "zod";

export type HostContext = {
  mode: "office" | "fake";
  caps: Capabilities;
  document: WordDocumentPort;
  queue: WriteQueue;
  /** Office's theme when known; the components choose their Fluent theme from it. */
  theme: "light" | "dark";
};

export type ServiceConfig = { apiBase: string; devToken: string };

declare global {
  interface Window {
    /** The fake document in fake mode, for e2e tests and debugging. */
    __counselFake?: FakeWordDocument;
  }
}

/** Fake mode behaves like Word with WordApi up to 1.8 and no WordApiDesktop. */
const FAKE_ENV: CapabilityEnv = {
  host: "Word",
  platform: "Fake",
  version: "fake",
  isSetSupported: (name, version) => {
    const [major, minor] = version.split(".").map(Number);
    return name === "WordApi" && major === 1 && minor !== undefined && minor <= 8;
  },
};

/** Fake mode applies with `?fake=1`, or when Office.js isn't loaded (a plain browser, or the CDN is unreachable). */
export async function bootHost(win: Window): Promise<HostContext> {
  const office = (win as Window & { Office?: typeof Office }).Office;
  const fake = new URLSearchParams(win.location.search).get("fake") === "1";
  if (fake || office === undefined) {
    const fakeDocument = createFakeWordDocument(mutualNda);
    win.__counselFake = fakeDocument;
    return {
      mode: "fake",
      caps: detectCapabilities(FAKE_ENV),
      document: fakeDocument,
      queue: new WriteQueue(),
      theme: "light",
    };
  }

  // In a plain browser onReady still resolves, with a null host (→ unsupported host) and possibly no context.
  const info = await office.onReady();
  const context = office.context as Office.Context | undefined;
  const caps = detectCapabilities({
    // The typings declare numeric enums, but at runtime these are strings such as "Word" and "Mac".
    host: String(info.host ?? ""),
    platform: String(info.platform ?? ""),
    version: context?.diagnostics?.version ?? "",
    isSetSupported: (name, version) => context?.requirements.isSetSupported(name, version) ?? false,
  });
  const queue = new WriteQueue();
  return {
    mode: "office",
    caps,
    document: createOfficeWordDocument({ caps, queue }),
    queue,
    theme: context?.officeTheme?.isDarkTheme ? "dark" : "light",
  };
}

const ServiceConfigSchema = z.object({ apiBase: z.string().min(1), devToken: z.string().min(1) });

const serviceUnavailable = (debug: unknown) =>
  new CounselError({
    kind: "network",
    userMessageKey: "boot.serviceUnavailable",
    retryable: true,
    message: "Counsel service config unavailable",
    debug,
  });

/** Fetches the dev server's `/config.json`, which is only served while the agent's token file exists. */
export async function loadServiceConfig(fetchImpl: typeof fetch): Promise<ServiceConfig> {
  let res: Response;
  try {
    res = await fetchImpl("/config.json", { cache: "no-store" });
  } catch (error) {
    throw serviceUnavailable({ cause: error });
  }
  if (!res.ok) throw serviceUnavailable({ status: res.status });
  let body: unknown;
  try {
    body = await res.json();
  } catch {
    body = undefined;
  }
  const parsed = ServiceConfigSchema.safeParse(body);
  if (!parsed.success) {
    throw new CounselError({
      kind: "protocol",
      userMessageKey: "boot.serviceUnavailable",
      retryable: true,
      message: "Invalid Counsel service config",
    });
  }
  return parsed.data;
}
