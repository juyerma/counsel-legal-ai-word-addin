import { expect, test, vi } from "vitest";
import {
  createKeychainStore,
  createMemoryStore,
  type KeyringModule,
  SecretStoreUnavailable,
} from "../src/auth/secretStore";

// No test may reach the real keychain: the native module itself is replaced by an in-memory one.
const native = vi.hoisted(() => ({ items: new Map<string, string>() }));
vi.mock("@napi-rs/keyring", () => ({
  AsyncEntry: class {
    private readonly key: string;
    constructor(service: string, account: string) {
      this.key = `${service}/${account}`;
    }
    getPassword(): Promise<string | null> {
      return Promise.resolve(native.items.get(this.key) ?? null);
    }
    setPassword(value: string): Promise<void> {
      native.items.set(this.key, value);
      return Promise.resolve();
    }
    deletePassword(): Promise<boolean> {
      return Promise.resolve(native.items.delete(this.key));
    }
  },
}));

const SECRET = '{"accessToken":"ghu_16C7e42F292c6912E7710c838347Ae178B4a"}';

/** An in-memory stand-in for `@napi-rs/keyring`, keyed by service and account, with its loader. */
function fakeKeyring() {
  const items = new Map<string, string>();
  const entries: Array<[string, string]> = [];
  class AsyncEntry {
    private readonly key: string;
    constructor(service: string, account: string) {
      entries.push([service, account]);
      this.key = `${service}/${account}`;
    }
    getPassword(): Promise<string | null> {
      return Promise.resolve(items.get(this.key) ?? null);
    }
    setPassword(value: string): Promise<void> {
      items.set(this.key, value);
      return Promise.resolve();
    }
    deletePassword(): Promise<boolean> {
      return Promise.resolve(items.delete(this.key));
    }
  }
  const load = vi.fn((): Promise<KeyringModule> => Promise.resolve({ AsyncEntry }));
  return { load, items, entries };
}

/** A loader for a keyring whose every call rejects the way a missing Secret Service does, quoting its input. */
function brokenKeyring(): () => Promise<KeyringModule> {
  const fail = (detail = ""): Promise<never> =>
    Promise.reject(new Error(`Platform secure storage failure: no Secret Service ${detail}`));
  class AsyncEntry {
    getPassword(): Promise<string | null> {
      return fail();
    }
    setPassword(value: string): Promise<void> {
      return fail(value);
    }
    deletePassword(): Promise<boolean> {
      return fail();
    }
  }
  return () => Promise.resolve({ AsyncEntry });
}

async function caught(promise: Promise<unknown>): Promise<unknown> {
  try {
    await promise;
  } catch (error) {
    return error;
  }
  throw new Error("expected a rejection");
}

test("the memory store round-trips and deletes", async () => {
  const store = createMemoryStore();
  expect(store.kind).toBe("memory");
  expect(await store.get()).toBeUndefined();

  await store.set(SECRET);
  expect(await store.get()).toBe(SECRET);
  await store.delete();
  expect(await store.get()).toBeUndefined();
  await store.delete();

  expect(await createMemoryStore("seed").get()).toBe("seed");
});

test("the keychain store round-trips under Counsel/github and deletes", async () => {
  const keyring = fakeKeyring();
  const store = createKeychainStore({ loadKeyring: keyring.load });
  expect(store.kind).toBe("keychain");
  expect(keyring.load).not.toHaveBeenCalled();

  expect(await store.get()).toBeUndefined();
  await store.set(SECRET);
  expect(keyring.items.get("Counsel/github")).toBe(SECRET);
  expect(await store.get()).toBe(SECRET);
  await store.delete();
  expect(await store.get()).toBeUndefined();
  await store.delete();

  expect(keyring.load).toHaveBeenCalledTimes(1);
  expect(new Set(keyring.entries.map((entry) => entry.join("/")))).toEqual(new Set(["Counsel/github"]));
});

test("by default the keychain store loads @napi-rs/keyring", async () => {
  const store = createKeychainStore();

  await store.set(SECRET);
  expect(native.items.get("Counsel/github")).toBe(SECRET);
  expect(await store.get()).toBe(SECRET);
  await store.delete();
  expect(native.items.size).toBe(0);
});

test("the keychain store uses the service and account it is given", async () => {
  const keyring = fakeKeyring();
  const store = createKeychainStore({ service: "Counsel Dev", account: "octo", loadKeyring: keyring.load });

  await store.set("value");

  expect([...keyring.items.keys()]).toEqual(["Counsel Dev/octo"]);
});

test("the keychain store reports SecretStoreUnavailable when the native module fails", async () => {
  const load = vi.fn((): Promise<KeyringModule> => Promise.reject(new Error("Cannot find native binding")));
  const store = createKeychainStore({ loadKeyring: load });

  for (const attempt of [store.get(), store.set(SECRET), store.delete()]) {
    expect(await caught(attempt)).toBeInstanceOf(SecretStoreUnavailable);
  }
});

test("a keychain that can't be used reports SecretStoreUnavailable without the value", async () => {
  const store = createKeychainStore({ loadKeyring: brokenKeyring() });

  const errors = [await caught(store.get()), await caught(store.set(SECRET)), await caught(store.delete())];

  for (const error of errors) {
    expect(error).toBeInstanceOf(SecretStoreUnavailable);
    expect(error).toBeInstanceOf(Error);
    const err = error as Error;
    const text = [String(err), err.message, err.stack ?? "", JSON.stringify(err), String(err.cause)].join("\n");
    expect(text).not.toContain("ghu_");
  }
  expect((errors[1] as Error).name).toBe("SecretStoreUnavailable");
});
