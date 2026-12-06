import { FluentProvider, makeStaticStyles, makeStyles } from "@fluentui/react-components";
import { MotionConfig } from "motion/react";
import type { ReactNode } from "react";
import { fluentThemes } from "./fluentTheme";
import { usePrefersReducedMotion } from "./reducedMotion";
import { counselTokens, type CounselTheme } from "./tokens";

const useStaticStyles = makeStaticStyles({ body: { margin: 0 } });

const useStyles = makeStyles({
  root: { backgroundColor: "var(--c-bg)", color: "var(--c-ink)" },
});

/**
 * The pane fills the window. Not in the class: Fluent gives the root's class to every portal (tooltips, menus,
 * dialogs), whose node sits above the pane, so one as tall as the window would take every click.
 */
const FILL_WINDOW = { minHeight: "100vh" };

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
      style={{ ...counselTokens[theme], ...FILL_WINDOW }}
      data-theme={theme}
      data-reduced-motion={reduced ? "true" : undefined}
    >
      <MotionConfig reducedMotion="user">{children}</MotionConfig>
    </FluentProvider>
  );
}
