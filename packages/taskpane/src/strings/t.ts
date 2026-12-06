import en from "./en.json";

export type StringKey = keyof typeof en;

const strings: Readonly<Record<string, string>> = en;

/** Whether `key` has an English string; use it to fall back to a generic key. */
export function hasString(key: string): key is StringKey {
  return Object.hasOwn(strings, key);
}

/**
 * The English string for `key`, or the key itself when there is none. Each `{name}` placeholder is replaced by
 * `vars[name]`; a placeholder without a value stays as written.
 */
export function t(key: string, vars?: Record<string, string | number>): string {
  const text = hasString(key) ? strings[key] ?? key : key;
  if (vars === undefined) return text;
  return text.replace(/\{(\w+)\}/g, (placeholder, name: string) =>
    Object.hasOwn(vars, name) ? String(vars[name]) : placeholder,
  );
}
