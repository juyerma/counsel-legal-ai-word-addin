import { createDarkTheme, createLightTheme, type BrandVariants, type Theme } from "@fluentui/react-components";
import { counselPalettes, RADIUS_BTN, RADIUS_CARD, RADIUS_COMPOSER, type CounselTheme } from "./tokens";

/**
 * A warm grey ramp in place of Fluent's blue brand, so every brand-derived token (spinner tracks, selected and
 * inverted states, brand backgrounds) is monochrome. The tokens that matter most are then set to the palette.
 */
const greyBrand: BrandVariants = {
  10: "#0B0A09",
  20: "#1B1A19",
  30: "#2A2928",
  40: "#3A3938",
  50: "#4A4947",
  60: "#5A5857",
  70: "#696866",
  80: "#797876",
  90: "#898785",
  100: "#999795",
  110: "#A8A7A4",
  120: "#B8B6B4",
  130: "#C8C6C3",
  140: "#D8D6D3",
  150: "#E7E5E2",
  160: "#F7F5F2",
};

/** Fluent's web theme on the grey ramp, with its neutral, brand and radius tokens set to the editorial palette. */
function editorialTheme(theme: CounselTheme): Theme {
  const p = counselPalettes[theme];
  return {
    ...(theme === "dark" ? createDarkTheme(greyBrand) : createLightTheme(greyBrand)),
    colorNeutralBackground1: p.surface,
    colorNeutralBackground1Hover: p.soft,
    colorNeutralBackground1Pressed: p.line,
    colorNeutralBackground1Selected: p.soft,
    colorNeutralBackground2: p.bg,
    colorNeutralBackground3: p.soft,
    colorSubtleBackgroundHover: p.soft,
    colorSubtleBackgroundPressed: p.line,
    colorSubtleBackgroundSelected: p.soft,
    colorNeutralForeground1: p.ink,
    colorNeutralForeground1Hover: p.ink,
    colorNeutralForeground1Pressed: p.ink,
    colorNeutralForeground1Selected: p.ink,
    colorNeutralForeground2: p.ink,
    colorNeutralForeground2Hover: p.ink,
    colorNeutralForeground2Pressed: p.ink,
    colorNeutralForeground2Selected: p.ink,
    colorNeutralForeground2BrandHover: p.ink,
    colorNeutralForeground2BrandPressed: p.ink,
    colorNeutralForeground2BrandSelected: p.ink,
    colorNeutralForeground3: p.muted,
    colorNeutralForeground3BrandHover: p.ink,
    colorNeutralForeground3BrandPressed: p.ink,
    colorNeutralForeground3BrandSelected: p.ink,
    colorNeutralForeground4: p.muted,
    colorNeutralStroke2: p.line,
    colorNeutralStroke3: p.line,
    colorNeutralStrokeAccessibleSelected: p.ink,
    colorBrandBackground: p.primary,
    colorBrandBackgroundHover: p.primaryHover,
    colorBrandBackgroundPressed: p.primaryPressed,
    colorBrandBackgroundSelected: p.primaryPressed,
    colorNeutralForegroundOnBrand: p.onPrimary,
    colorBrandForeground1: p.ink,
    colorBrandForeground2: p.ink,
    colorBrandForeground2Hover: p.ink,
    colorBrandForeground2Pressed: p.ink,
    colorBrandForegroundLink: p.ink,
    colorBrandForegroundLinkHover: p.ink,
    colorBrandForegroundLinkPressed: p.ink,
    colorBrandForegroundLinkSelected: p.ink,
    colorBrandStroke1: p.ink,
    colorBrandStroke2: p.line,
    colorCompoundBrandBackground: p.primary,
    colorCompoundBrandBackgroundHover: p.primaryHover,
    colorCompoundBrandBackgroundPressed: p.primaryPressed,
    colorCompoundBrandForeground1: p.ink,
    colorCompoundBrandForeground1Hover: p.ink,
    colorCompoundBrandForeground1Pressed: p.ink,
    colorCompoundBrandStroke: p.ink,
    colorCompoundBrandStrokeHover: p.ink,
    colorCompoundBrandStrokePressed: p.ink,
    borderRadiusMedium: RADIUS_BTN,
    borderRadiusLarge: RADIUS_CARD,
    borderRadiusXLarge: RADIUS_COMPOSER,
    fontSizeBase300: "13px",
  };
}

export const fluentThemes: Record<CounselTheme, Theme> = {
  light: editorialTheme("light"),
  dark: editorialTheme("dark"),
};
