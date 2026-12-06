const BUILT_IN_HEADING = /^Heading([1-9])$/;

/** Outline level of a heading-styled paragraph: `Heading1`…`Heading9` → 0–8, other `Heading…` styles → 0. */
export function headingLevel(styleBuiltIn: string | undefined, style: string | undefined): number | undefined {
  const builtIn = styleBuiltIn === undefined ? undefined : BUILT_IN_HEADING.exec(styleBuiltIn)?.[1];
  if (builtIn !== undefined) return Number(builtIn) - 1;
  return style?.startsWith("Heading") ? 0 : undefined;
}
