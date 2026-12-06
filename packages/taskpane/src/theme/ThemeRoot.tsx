import { FluentProvider, makeStaticStyles, makeStyles } from "@fluentui/react-components";
import { MotionConfig } from "motion/react";
import type { ReactNode } from "react";
import { fluentThemes } from "./fluentTheme";
import { usePrefersReducedMotion } from "./reducedMotion";
import { counselTokens, type CounselTheme } from "./tokens";

const useStaticStyles = makeStaticStyles({ body: { margin: 0 } });

const useStyles = makeStyles({
  root: { minHeight: "100vh", backgroundColor: "var(--c-bg)", color: "var(--c-ink)" },
});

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
