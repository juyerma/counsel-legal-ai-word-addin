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
  getPassword(): string | null;
  setPassword(value: string): void;
  deletePassword(): boolean;
};

/** The part of `@napi-rs/keyring` the keychain store uses. */
export type KeyringModule = { Entry: new (service: string, account: string) => KeyringEntry };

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

  async function use<T>(action: string, run: (entry: KeyringEntry) => T): Promise<T> {
    let entry: KeyringEntry;
    try {
      keyring ??= loadKeyring();
      const { Entry } = await keyring;
      entry = new Entry(service, account);
    } catch {
      throw new SecretStoreUnavailable("The keychain module couldn't be loaded.");
    }
    try {
      return run(entry);
    } catch {
      // The native error is dropped rather than wrapped: it is platform detail and could echo what it was given.
      throw new SecretStoreUnavailable(`The keychain couldn't be ${action}.`);
    }
  }

  return {
    kind: "keychain",
    get: () => use("read", (entry) => entry.getPassword() ?? undefined),
    set: (value) => use("written", (entry) => void entry.setPassword(value)),
    delete: () => use("written", (entry) => void entry.deletePassword()),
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
