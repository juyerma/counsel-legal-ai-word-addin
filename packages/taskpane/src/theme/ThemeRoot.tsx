import {
  FluentProvider,
  makeStaticStyles,
  makeStyles,
  webDarkTheme,
  webLightTheme,
  type Theme,
} from "@fluentui/react-components";
import { MotionConfig } from "motion/react";
import { useSyncExternalStore, type ReactNode } from "react";
import {
  counselPalettes,
  counselTokens,
  RADIUS_BTN,
  RADIUS_CARD,
  RADIUS_COMPOSER,
  type CounselTheme,
} from "./tokens";

/** Fluent's web theme with its neutral, brand and radius tokens set to the editorial palette. */
function editorialTheme(theme: CounselTheme): Theme {
  const p = counselPalettes[theme];
  return {
    ...(theme === "dark" ? webDarkTheme : webLightTheme),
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
    colorNeutralForeground4: p.muted,
    colorNeutralStroke2: p.line,
    colorNeutralStroke3: p.line,
    colorBrandBackground: p.primary,
    colorBrandBackgroundHover: p.primaryHover,
    colorBrandBackgroundPressed: p.primaryPressed,
    colorBrandBackgroundSelected: p.primaryPressed,
    colorNeutralForegroundOnBrand: p.onPrimary,
    colorBrandForeground1: p.ink,
    colorBrandForeground2: p.ink,
    colorBrandForegroundLink: p.ink,
    colorBrandForegroundLinkHover: p.ink,
    colorBrandForegroundLinkPressed: p.ink,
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

const fluentThemes: Record<CounselTheme, Theme> = { light: editorialTheme("light"), dark: editorialTheme("dark") };

const useStaticStyles = makeStaticStyles({ body: { margin: 0 } });

const useStyles = makeStyles({
  root: { minHeight: "100vh", backgroundColor: "var(--c-bg)", color: "var(--c-ink)" },
});

const REDUCED_MOTION = "(prefers-reduced-motion: reduce)";

/** The reduced-motion media query; undefined where there is no `matchMedia` (jsdom). */
const reducedMotionQuery = (): MediaQueryList | undefined =>
  typeof window.matchMedia === "function" ? window.matchMedia(REDUCED_MOTION) : undefined;

function subscribeReducedMotion(onChange: () => void): () => void {
  const query = reducedMotionQuery();
  query?.addEventListener("change", onChange);
  return () => query?.removeEventListener("change", onChange);
}

/** Whether the system asks for reduced motion; follows changes to the setting. */
function usePrefersReducedMotion(): boolean {
  return useSyncExternalStore(subscribeReducedMotion, () => reducedMotionQuery()?.matches ?? false);
}

export type ThemeRootProps = {
  theme: CounselTheme;
  children?: ReactNode;
};

/**
 * The pane's theme: Fluent restyled to the editorial palette, the palette as `--c-*` CSS variables, and motion that
 * honours the system's reduced-motion setting (`data-reduced-motion="true"` on the root while it is on).
 */
export function ThemeRoot({ theme, children }: ThemeRootProps) {
  useStaticStyles();
  const styles = useStyles();
  const reduced = usePrefersReducedMotion();
  return (
    <FluentProvider
      theme={fluentThemes[theme]}
      className={styles.root}
      style={counselTokens[theme]}
      data-theme={theme}
      data-reduced-motion={reduced ? "true" : undefined}
    >
      <MotionConfig reducedMotion="user">{children}</MotionConfig>
    </FluentProvider>
  );
}
