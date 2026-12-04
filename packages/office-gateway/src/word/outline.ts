import type { OutlineItem, OutlineResult } from "@counsel/shared";

export type OutlineSource = {
  pid: string;
  ordinal: number;
  text: string;
  styleBuiltIn?: string;
  style?: string;
  /** Present only for list items. */
  listLevel?: number;
  listString?: string;
};

const LABEL_LENGTH = 40;
const FIRST_LINE_LENGTH = 120;
const BUILT_IN_HEADING = /^Heading([1-9])$/;

/** Outline level of a heading-styled paragraph: `Heading1`…`Heading9` → 0–8, other `Heading…` styles → 0. */
export function headingLevel(styleBuiltIn: string | undefined, style: string | undefined): number | undefined {
  const builtIn = styleBuiltIn === undefined ? undefined : BUILT_IN_HEADING.exec(styleBuiltIn)?.[1];
  if (builtIn !== undefined) return Number(builtIn) - 1;
  return style?.startsWith("Heading") ? 0 : undefined;
}

function outlineLevel(s: OutlineSource): number | undefined {
  const heading = headingLevel(s.styleBuiltIn, s.style);
  if (heading !== undefined) return heading;
  return s.listLevel !== undefined && s.listLevel <= 1 ? s.listLevel : undefined;
}

/** Headings and list items at level 0–1, in document order, cut to `maxItems`. */
export function buildOutline(src: OutlineSource[], maxItems: number, paragraphCount: number): OutlineResult {
  const items: OutlineItem[] = [];
  for (const s of src) {
    const level = outlineLevel(s);
    if (level === undefined) continue;
    items.push({
      pid: s.pid,
      ordinal: s.ordinal,
      label: s.listString ? s.listString : s.text.slice(0, LABEL_LENGTH),
      firstLine: s.text.slice(0, FIRST_LINE_LENGTH),
      level,
    });
  }
  return { paragraphCount, items: items.slice(0, maxItems), truncated: items.length > maxItems };
}
