import { expect, test } from "vitest";
import { readOfficeHost } from "../src/officeHost";

type ContextStub = {
  diagnostics?: { version: string };
  requirements?: { isSetSupported(name: string, version: string): boolean };
  officeTheme?: { isDarkTheme?: boolean };
};

/** An `Office` stub whose `context` only appears once `onReady` resolves, as in a host that is still loading. */
function officeStub(host: string | null, context: ContextStub | undefined) {
  const stub: { context?: ContextStub; onReady(): Promise<{ host: string | null; platform: string | null }> } = {
    onReady() {
      stub.context = context;
      return Promise.resolve({ host, platform: host === null ? null : "Mac" });
    },
  };
  return stub as unknown as typeof Office;
}

const fullContext = (isDarkTheme: boolean): ContextStub => ({
  diagnostics: { version: "16.0.18000.20000" },
  requirements: { isSetSupported: (name, version) => name === "WordApi" && version === "1.6" },
  officeTheme: { isDarkTheme },
});

test.each(["Word", "Outlook", "Excel"])("reads %s's host, platform, build and requirement sets after onReady", async (host) => {
  const { env, theme } = await readOfficeHost(officeStub(host, fullContext(false)));

  expect(env).toMatchObject({ host, platform: "Mac", version: "16.0.18000.20000" });
  expect(env.isSetSupported("WordApi", "1.6")).toBe(true);
  expect(env.isSetSupported("WordApi", "1.7")).toBe(false);
  expect(theme).toBe("light");
});

test("reports the dark theme", async () => {
  const { theme } = await readOfficeHost(officeStub("Word", fullContext(true)));

  expect(theme).toBe("dark");
});

test("missing diagnostics and theme → empty build and light theme", async () => {
  const { env, theme } = await readOfficeHost(
    officeStub("Word", { requirements: { isSetSupported: () => true } }),
  );

  expect(env.version).toBe("");
  expect(env.isSetSupported("WordApi", "1.6")).toBe(true);
  expect(theme).toBe("light");
});

test("outside Office (null host, no context) → empty env that supports nothing", async () => {
  const { env, theme } = await readOfficeHost(officeStub(null, undefined));

  expect(env).toMatchObject({ host: "", platform: "", version: "" });
  expect(env.isSetSupported("WordApi", "1.1")).toBe(false);
  expect(theme).toBe("light");
});
