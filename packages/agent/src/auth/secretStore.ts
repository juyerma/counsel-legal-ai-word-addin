/** Holds one secret string, such as the saved GitHub sign-in. */
export interface SecretStore {
  get(): Promise<string | undefined>;
  set(value: string): Promise<void>;
  delete(): Promise<void>;
  readonly kind: "keychain" | "memory";
}

/** The OS keychain can't be loaded, read or written. The message never carries the secret. */
export class SecretStoreUnavailable extends Error {
  constructor(message = "The keychain can't be used on this machine.") {
    super(message);
    this.name = "SecretStoreUnavailable";
  }
}

type KeyringEntry = {
  getPassword(): Promise<string | null>;
  setPassword(value: string): Promise<void>;
  deletePassword(): Promise<boolean>;
};

/**
 * The part of `@napi-rs/keyring` the keychain store uses. Its async entry runs keychain calls off the main thread, so
 * the service keeps answering while the OS waits for the user to allow access.
 */
export type KeyringModule = { AsyncEntry: new (service: string, account: string) => KeyringEntry };

/**
 * A store in the OS keychain (macOS Keychain, Windows Credential Manager, Linux Secret Service). The native module is
 * loaded on first use, so a machine without it only fails when the store is touched; every failure, including a
 * missing module, rejects with `SecretStoreUnavailable`.
 */
export function createKeychainStore(opts?: {
  service?: string;
  account?: string;
  loadKeyring?: () => Promise<KeyringModule>;
}): SecretStore {
  const service = opts?.service ?? "Counsel";
  const account = opts?.account ?? "github";
  const loadKeyring = opts?.loadKeyring ?? (() => import("@napi-rs/keyring"));
  let keyring: Promise<KeyringModule> | undefined;

  async function use<T>(action: string, run: (entry: KeyringEntry) => Promise<T>): Promise<T> {
    let entry: KeyringEntry;
    try {
      keyring ??= loadKeyring();
      const { AsyncEntry } = await keyring;
      entry = new AsyncEntry(service, account);
    } catch {
      throw new SecretStoreUnavailable("The keychain module couldn't be loaded.");
    }
    try {
      return await run(entry);
    } catch {
      // The native error is dropped rather than wrapped: it is platform detail and could echo what it was given.
      throw new SecretStoreUnavailable(`The keychain couldn't be ${action}.`);
    }
  }

  return {
    kind: "keychain",
    get: () => use("read", async (entry) => (await entry.getPassword()) ?? undefined),
    set: (value) => use("written", (entry) => entry.setPassword(value)),
    delete: () =>
      use("written", async (entry) => {
        await entry.deletePassword();
      }),
  };
}

/** A store that lasts as long as the process. */
export function createMemoryStore(initial?: string): SecretStore {
  let value = initial;
  return {
    kind: "memory",
    get: () => Promise.resolve(value),
    set: (next) => {
      value = next;
      return Promise.resolve();
    },
    delete: () => {
      value = undefined;
      return Promise.resolve();
    },
  };
}
