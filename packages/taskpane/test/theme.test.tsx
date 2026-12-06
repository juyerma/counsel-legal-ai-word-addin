import { act, cleanup, fireEvent, render, screen } from "@testing-library/react";
import { afterEach, describe, expect, test, vi } from "vitest";
import { PaneHeader } from "../src/app/PaneHeader";
import { enterVariants } from "../src/theme/motion";
import { ThemeRoot } from "../src/theme/ThemeRoot";
import { counselTokens } from "../src/theme/tokens";
import { t } from "../src/strings/t";

type Listener = (event: { matches: boolean }) => void;

/** Stubs `window.matchMedia` with fixed answers per query; `set` flips one and notifies its listeners. */
function mockMatchMedia(answers: Record<string, boolean>) {
  const listeners = new Map<string, Set<Listener>>();
  const of = (query: string) => listeners.get(query) ?? listeners.set(query, new Set()).get(query)!;
  vi.stubGlobal(
    "matchMedia",
    vi.fn((query: string) => ({
      get matches() {
        return answers[query] ?? false;
      },
      media: query,
      addEventListener: (_: "change", listener: Listener) => of(query).add(listener),
      removeEventListener: (_: "change", listener: Listener) => of(query).delete(listener),
    })),
  );
  return {
    set(query: string, matches: boolean) {
      answers[query] = matches;
      for (const listener of of(query)) listener({ matches });
    },
  };
}

const rootStyle = () => document.querySelector<HTMLElement>("[data-theme]")!.style;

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
    render(<PaneHeader title="Conform the MSA" canStartNew={false} onNewThread={vi.fn()} />);
    expect(screen.getByRole("heading", { name: "Conform the MSA" })).toBeTruthy();
    expect(screen.getByRole<HTMLButtonElement>("button", { name: "New thread" }).disabled).toBe(true);
  });

  test("shows the default title and starts a new thread when allowed", () => {
    const onNewThread = vi.fn();
    render(<PaneHeader canStartNew onNewThread={onNewThread} />);

    expect(screen.getByRole("heading", { name: t("app.title") })).toBeTruthy();
    fireEvent.click(screen.getByRole("button", { name: t("thread.new") }));
    expect(onNewThread).toHaveBeenCalledTimes(1);
  });
});
