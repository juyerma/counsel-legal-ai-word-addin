import { Tooltip, webDarkTheme, webLightTheme } from "@fluentui/react-components";
import { act, cleanup, fireEvent, render, renderHook, screen } from "@testing-library/react";
import { afterEach, describe, expect, test, vi } from "vitest";
import { PaneHeader } from "../src/app/PaneHeader";
import { fluentThemes } from "../src/theme/fluentTheme";
import { enterVariants } from "../src/theme/motion";
import { usePrefersReducedMotion } from "../src/theme/reducedMotion";
import { ThemeRoot } from "../src/theme/ThemeRoot";
import { counselTokens } from "../src/theme/tokens";
import { t } from "../src/strings/t";

type Listener = (event: { matches: boolean }) => void;

/**
 * Stubs `window.matchMedia` with fixed answers per query; `set` flips one and notifies its listeners, `calls` counts
 * the queries made.
 */
function mockMatchMedia(answers: Record<string, boolean>) {
  const listeners = new Map<string, Set<Listener>>();
  const of = (query: string) => listeners.get(query) ?? listeners.set(query, new Set()).get(query)!;
  const matchMedia = vi.fn((query: string) => ({
    get matches() {
      return answers[query] ?? false;
    },
    media: query,
    addEventListener: (_: "change", listener: Listener) => of(query).add(listener),
    removeEventListener: (_: "change", listener: Listener) => of(query).delete(listener),
  }));
  vi.stubGlobal("matchMedia", matchMedia);
  return {
    calls: () => matchMedia.mock.calls.length,
    set(query: string, matches: boolean) {
      answers[query] = matches;
      for (const listener of of(query)) listener({ matches });
    },
  };
}

const rootStyle = () => document.querySelector<HTMLElement>("[data-theme]")!.style;

/** How far a `#RRGGBB` colour is from grey: its largest channel minus its smallest; 0 for anything else. */
function chroma(value: string): number {
  if (!/^#[0-9a-f]{6}$/i.test(value)) return 0;
  const channels = [1, 3, 5].map((i) => parseInt(value.slice(i, i + 2), 16));
  return Math.max(...channels) - Math.min(...channels);
}

/** WCAG 2 contrast ratio of two `#RRGGBB` colours. */
function contrast(a: string, b: string): number {
  const luminance = (hex: string) => {
    const [r, g, b] = [1, 3, 5].map((i) => {
      const c = parseInt(hex.slice(i, i + 2), 16) / 255;
      return c <= 0.04045 ? c / 12.92 : ((c + 0.055) / 1.055) ** 2.4;
    }) as [number, number, number];
    return 0.2126 * r + 0.7152 * g + 0.0722 * b;
  };
  const [hi, lo] = [luminance(a), luminance(b)].sort((x, y) => y - x) as [number, number];
  return (hi + 0.05) / (lo + 0.05);
}

afterEach(() => {
  cleanup();
  vi.unstubAllGlobals();
});

describe("ThemeRoot", () => {
  test("ThemeRoot marks reduced motion from the media query", () => {
    mockMatchMedia({ "(prefers-reduced-motion: reduce)": true });
    render(
      <ThemeRoot theme="light">
        <span>child</span>
      </ThemeRoot>,
    );
    expect(document.querySelector('[data-reduced-motion="true"]')).not.toBeNull();
    expect(screen.getByText("child")).toBeTruthy();
  });

  test("follows changes to the reduced-motion preference", () => {
    const media = mockMatchMedia({ "(prefers-reduced-motion: reduce)": false });
    render(<ThemeRoot theme="light" />);
    expect(document.querySelector("[data-reduced-motion]")).toBeNull();

    act(() => media.set("(prefers-reduced-motion: reduce)", true));
    expect(document.querySelector('[data-reduced-motion="true"]')).not.toBeNull();

    act(() => media.set("(prefers-reduced-motion: reduce)", false));
    expect(document.querySelector("[data-reduced-motion]")).toBeNull();
  });

  test("ThemeRoot exposes the editorial tokens as CSS variables", () => {
    render(
      <ThemeRoot theme="light">
        <span />
      </ThemeRoot>,
    );
    expect(rootStyle().getPropertyValue("--c-ins")).toBe("#2457C5");
    expect(rootStyle().getPropertyValue("--c-radius-card")).toBe("14px");
  });

  test("uses the dark token set for a dark Office theme", () => {
    render(<ThemeRoot theme="dark" />);
    expect(rootStyle().getPropertyValue("--c-bg")).toBe("#1B1A18");
    expect(rootStyle().getPropertyValue("--c-ins")).toBe("#7AA2F7");
  });

  test("the pane fills the window, but a portal (tooltip, menu) doesn't cover it", () => {
    render(
      <ThemeRoot theme="light">
        <Tooltip content="Why" relationship="description" visible>
          <button type="button">Target</button>
        </Tooltip>
      </ThemeRoot>,
    );
    const portal = document.querySelector<HTMLElement>("[data-portal-node]");
    expect(portal?.textContent).toBe("Why");
    expect(getComputedStyle(document.querySelector("[data-theme]")!).minHeight).toBe("100vh");
    // Portals sit above the pane: one as tall as the window would take every click.
    expect(getComputedStyle(portal!).minHeight).not.toBe("100vh");
  });
});

describe("usePrefersReducedMotion", () => {
  test("follows the media query, reading it once per component", () => {
    const media = mockMatchMedia({ "(prefers-reduced-motion: reduce)": false });
    const { result, rerender } = renderHook(() => usePrefersReducedMotion());
    expect(result.current).toBe(false);

    act(() => media.set("(prefers-reduced-motion: reduce)", true));
    rerender();
    expect(result.current).toBe(true);
    expect(media.calls()).toBe(1);
  });

  test("is false where there is no matchMedia", () => {
    expect(renderHook(() => usePrefersReducedMotion()).result.current).toBe(false);
  });
});

describe("editorial tokens", () => {
  test.each(["light", "dark"] as const)("text colours meet 4.5:1 contrast in the %s set", (theme) => {
    const c = counselTokens[theme];
    const pairs: [string, string][] = [
      ["--c-ink", "--c-bg"],
      ["--c-ink", "--c-surface"],
      ["--c-ink", "--c-soft"],
      ["--c-ink", "--c-src"],
      ["--c-muted", "--c-bg"],
      ["--c-muted", "--c-surface"],
      ["--c-muted", "--c-soft"],
      ["--c-on-primary", "--c-primary"],
      ["--c-chip-ink", "--c-chip"],
      ["--c-ins", "--c-surface"],
      ["--c-del", "--c-surface"],
    ];
    for (const [fg, bg] of pairs) {
      expect({ fg, bg, ratio: contrast(c[fg]!, c[bg]!) >= 4.5 }).toEqual({ fg, bg, ratio: true });
    }
  });
});

describe("Fluent theme", () => {
  test.each(["light", "dark"] as const)("the %s theme has no Fluent blue: brand tokens are grey", (theme) => {
    const fluent = fluentThemes[theme];
    const web = theme === "dark" ? webDarkTheme : webLightTheme;
    const blueByDefault = ["colorBrandStroke2Contrast", "colorBrandBackground2", "colorNeutralForeground3BrandHover"];
    for (const key of blueByDefault as (keyof typeof web)[]) expect(fluent[key]).not.toBe(web[key]);
    // Status and palette ramps (error red, success green…) keep their colour; everything else is a warm grey.
    const coloured = Object.entries(fluent).filter(
      ([key, value]) => !/^color(Palette|Status)/.test(key) && typeof value === "string" && chroma(value) > 16,
    );
    expect(coloured).toEqual([]);
  });
});

describe("enterVariants", () => {
  test("reduced motion never moves and is instant", () => {
    const variants = JSON.stringify(enterVariants(true));
    expect(variants).not.toMatch(/"(x|y|scale)"/);
    for (const duration of variants.match(/"duration":[\d.]+/g) ?? []) {
      expect(Number(duration.split(":")[1])).toBeLessThanOrEqual(0.1);
    }
  });
});

describe("PaneHeader", () => {
  test("New thread is disabled while a run is active", () => {
    render(
      <PaneHeader
        matter={null}
        historyOpen={false}
        onHistory={vi.fn()}
        showNewThread
        canStartNew={false}
        onNewThread={vi.fn()}
        settingsOpen={false}
        onSettings={vi.fn()}
      />,
    );
    expect(screen.getByRole<HTMLButtonElement>("button", { name: "New thread" }).disabled).toBe(true);
  });

  test("is headed Counsel, holds the matter, and starts a new thread when allowed", () => {
    const onNewThread = vi.fn();
    render(
      <PaneHeader
        matter={<button>Matter</button>}
        historyOpen={false}
        onHistory={vi.fn()}
        showNewThread
        canStartNew
        onNewThread={onNewThread}
        settingsOpen={false}
        onSettings={vi.fn()}
      />,
    );

    expect(screen.getByRole("heading", { name: t("app.title") })).toBeTruthy();
    expect(screen.getByRole("button", { name: "Matter" })).toBeTruthy();
    fireEvent.click(screen.getByRole("button", { name: t("thread.new") }));
    expect(onNewThread).toHaveBeenCalledTimes(1);
  });
});
