import en from "./en.json";

export type StringKey = keyof typeof en;

const strings: Readonly<Record<string, string>> = en;

const plurals = new Intl.PluralRules("en");

/** Whether `key` has an English string; use it to fall back to a generic key. */
export function hasString(key: string): key is StringKey {
  return Object.hasOwn(strings, key);
}

const lookup = (key: string): string => (hasString(key) ? strings[key] ?? key : key);

/** `key.one` or `key.other` by the plural category of a numeric `n`, when both exist; otherwise `key`. */
function pluralKey(key: string, vars: Record<string, string | number>): string {
  const n = vars.n;
  if (typeof n !== "number" || !hasString(`${key}.one`) || !hasString(`${key}.other`)) return key;
  return plurals.select(n) === "one" ? `${key}.one` : `${key}.other`;
}

/**
 * The English string for `key`, or the key itself when there is none. With a numeric `vars.n`, `key.one` and
 * `key.other` are chosen by plural rules. Each `{name}` placeholder is replaced by `vars[name]`; a placeholder without
 * a value stays as written.
 */
export function t(key: string, vars?: Record<string, string | number>): string {
  if (vars === undefined) return lookup(key);
  return lookup(pluralKey(key, vars)).replace(/\{(\w+)\}/g, (placeholder, name: string) =>
    Object.hasOwn(vars, name) ? String(vars[name]) : placeholder,
  );
}
