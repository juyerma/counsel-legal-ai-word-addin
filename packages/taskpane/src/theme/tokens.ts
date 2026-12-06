export type CounselTheme = "light" | "dark";

/** The serif, for page titles and the "C" mark only. */
export const SERIF = '"Iowan Old Style", Charter, Georgia, serif';

/** One theme's colours. `src` is the source-chip background; its text is `ink`. */
export type CounselPalette = {
  bg: string;
  surface: string;
  soft: string;
  ink: string;
  muted: string;
  line: string;
  primary: string;
  onPrimary: string;
  chip: string;
  chipInk: string;
  src: string;
  ins: string;
  del: string;
  /** Fluent-only states of primary buttons; not exposed as CSS variables. */
  primaryHover: string;
  primaryPressed: string;
};

export const counselPalettes: Record<CounselTheme, CounselPalette> = {
  light: {
    bg: "#FAF9F7",
    surface: "#FFFFFF",
    soft: "#F2F0EC",
    ink: "#171717",
    muted: "#6E6A64",
    line: "#E6E2DC",
    primary: "#151515",
    onPrimary: "#FFFFFF",
    chip: "#E9EFEC",
    chipInk: "#2F6F62",
    src: "#EEECE8",
    ins: "#2457C5",
    del: "#C0392B",
    primaryHover: "#2B2B2B",
    primaryPressed: "#000000",
  },
  dark: {
    bg: "#1B1A18",
    surface: "#24221F",
    soft: "#2C2A26",
    ink: "#F2EFEA",
    muted: "#A39E96",
    line: "#3A3732",
    primary: "#F2EFEA",
    onPrimary: "#151515",
    chip: "#1F2B28",
    chipInk: "#7FB8A8",
    src: "#34312C",
    ins: "#7AA2F7",
    del: "#F28B82",
    primaryHover: "#FFFFFF",
    primaryPressed: "#DAD6CF",
  },
};

export const RADIUS_CARD = "14px";
export const RADIUS_BTN = "9px";
export const RADIUS_COMPOSER = "16px";

function cssVariables(p: CounselPalette): Record<string, string> {
  return {
    "--c-bg": p.bg,
    "--c-surface": p.surface,
    "--c-soft": p.soft,
    "--c-ink": p.ink,
    "--c-muted": p.muted,
    "--c-line": p.line,
    "--c-primary": p.primary,
    "--c-on-primary": p.onPrimary,
    "--c-chip": p.chip,
    "--c-chip-ink": p.chipInk,
    "--c-src": p.src,
    "--c-ins": p.ins,
    "--c-del": p.del,
    "--c-radius-card": RADIUS_CARD,
    "--c-radius-btn": RADIUS_BTN,
    "--c-radius-composer": RADIUS_COMPOSER,
    "--c-serif": SERIF,
  };
}

/**
 * The editorial tokens as CSS custom properties, set on the pane root by `ThemeRoot`. Content that Fluent portals
 * out of the root (menus, tooltips, dialogs) can't see them and should use Fluent tokens, which carry the same values.
 */
export const counselTokens: Record<CounselTheme, Record<string, string>> = {
  light: cssVariables(counselPalettes.light),
  dark: cssVariables(counselPalettes.dark),
};
