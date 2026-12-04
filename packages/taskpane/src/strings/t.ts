import en from "./en.json";

export type StringKey = keyof typeof en;

const strings: Readonly<Record<string, string>> = en;

/** Whether `key` has an English string; use it to fall back to a generic key. */
export function hasString(key: string): key is StringKey {
  return Object.hasOwn(strings, key);
}

/** The English string for `key`, or the key itself when there is none. */
export function t(key: string): string {
  return hasString(key) ? strings[key] ?? key : key;
}
