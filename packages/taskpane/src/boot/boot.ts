import {
  CounselError,
  createFakeWordDocument,
  createMemoryDocumentSettings,
  createOfficeDocumentSettings,
  createOfficeWordDocument,
  createOfficeWordEditor,
  detectCapabilities,
  mutualNda,
  northwindMsa,
  readOfficeHost,
  WriteQueue,
  type Capabilities,
  type CapabilityEnv,
  type DocumentSettingsPort,
  type FakeWordDocument,
  type WordDocumentPort,
  type WordEditorPort,
} from "@counsel/office-gateway";
import { z } from "zod";

export type HostContext = {
  mode: "office" | "fake";
  caps: Capabilities;
  document: WordDocumentPort;
  /** Writes suggestions into the document; the same object as `document` in fake mode. */
  editor: WordEditorPort;
  /** The document's single writer, shared by `document` and `editor`. */
  queue: WriteQueue;
  /** Office's theme when known; the components choose their Fluent theme from it. */
  theme: "light" | "dark";
  /** The open document's settings (saved in the document in Office, in memory in fake mode). */
  settings: DocumentSettingsPort;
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

const OFFICE_NOT_LOADED_KEY = "boot.officeNotLoaded";

/** `bootHost` failed because Office.js isn't loaded; only reloading the pane loads it again. */
export function isOfficeNotLoaded(error: unknown): boolean {
  return error instanceof CounselError && error.userMessageKey === OFFICE_NOT_LOADED_KEY;
}

/**
 * Fake mode applies only with `?fake=1`; it opens the Mutual NDA with `?doc=nda` and the Northwind MSA otherwise.
 * Without Office.js (its CDN is unreachable, or a plain browser) boot fails: the fake would let Counsel answer about
 * a contract that isn't the open document.
 */
export async function bootHost(win: Window): Promise<HostContext> {
  const office = (win as Window & { Office?: typeof Office }).Office;
  const params = new URLSearchParams(win.location.search);
  if (params.get("fake") === "1") {
    const fakeDocument = createFakeWordDocument(params.get("doc") === "nda" ? mutualNda : northwindMsa);
    win.__counselFake = fakeDocument;
    return {
      mode: "fake",
      caps: detectCapabilities(FAKE_ENV),
      document: fakeDocument,
      editor: fakeDocument,
      queue: new WriteQueue(),
      theme: "light",
      settings: createMemoryDocumentSettings(),
    };
  }

  if (office === undefined) {
    throw new CounselError({
      kind: "office",
      userMessageKey: OFFICE_NOT_LOADED_KEY,
      retryable: true,
      message: "Office.js isn't loaded",
    });
  }
  const { env, theme } = await readOfficeHost(office);
  const caps = detectCapabilities(env);
  const queue = new WriteQueue();
  // Only hosts the pane blocks have no document settings (Outlook, or Office.js in a plain browser).
  const documentSettings = (office.context as Office.Context | undefined)?.document?.settings;
  return {
    mode: "office",
    caps,
    document: createOfficeWordDocument({ caps, queue }),
    editor: createOfficeWordEditor({ caps, queue }),
    queue,
    theme,
    settings:
      documentSettings === undefined
        ? createMemoryDocumentSettings()
        : createOfficeDocumentSettings(documentSettings),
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
