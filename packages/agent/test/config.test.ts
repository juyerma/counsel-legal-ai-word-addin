import fs from "node:fs/promises";
import path from "node:path";
import { fileURLToPath } from "node:url";
import { afterEach, describe, expect, it } from "vitest";
import { generateDevToken, removeDevToken, writeDevToken } from "../src/auth/devToken";
import { DEFAULT_GITHUB_CLIENT_ID } from "../src/auth/githubApp";
import { loadConfig } from "../src/config";

const testDir = path.dirname(fileURLToPath(import.meta.url));
const repoRoot = path.resolve(testDir, "../../..");

describe("loadConfig", () => {
  it("defaults", () => {
    expect(loadConfig({})).toEqual({
      host: "127.0.0.1",
      port: 4000,
      devTokenFile: path.join(repoRoot, ".counsel", "dev-token"),
      threadsDir: path.join(repoRoot, ".counsel", "threads"),
      defaultProvider: "mock",
      github: {
        clientId: DEFAULT_GITHUB_CLIENT_ID,
        baseUrl: "https://github.com",
        apiBaseUrl: "https://api.github.com",
        secretStore: "keychain",
      },
      providers: { copilot: { timeoutMs: 600000 } },
      paneDisconnectMs: 30000,
      heartbeatMs: 15000,
      runRetentionMs: 600000,
    });
  });

  it("config rejects COUNSEL_HOST=0.0.0.0", () => {
    expect(() => loadConfig({ COUNSEL_HOST: "0.0.0.0" })).toThrow(/COUNSEL_HOST/);
    expect(loadConfig({ COUNSEL_HOST: "127.0.0.1" }).host).toBe("127.0.0.1");
  });

  it("COUNSEL_DEV_TOKEN_FILE overrides the token path", () => {
    expect(loadConfig({ COUNSEL_DEV_TOKEN_FILE: "/x/token" }).devTokenFile).toBe("/x/token");
  });

  it("COUNSEL_THREADS_DIR overrides the threads directory, relative to the repo root", () => {
    expect(loadConfig({ COUNSEL_THREADS_DIR: "tmp/threads" }).threadsDir).toBe(path.join(repoRoot, "tmp", "threads"));
    expect(loadConfig({ COUNSEL_THREADS_DIR: "/x/threads" }).threadsDir).toBe("/x/threads");
    expect(loadConfig({ COUNSEL_THREADS_DIR: " " }).threadsDir).toBe(path.join(repoRoot, ".counsel", "threads"));
  });

  it("an Anthropic or OpenAI entry exists only when its key and model are set; Copilot's needs neither", () => {
    const config = loadConfig({
      COUNSEL_PROVIDER: "openai",
      COUNSEL_COPILOT_MODEL: "",
      ANTHROPIC_API_KEY: "sk-ant-test",
      COUNSEL_ANTHROPIC_MODEL: "",
      OPENAI_API_KEY: "sk-oai-test",
      COUNSEL_OPENAI_MODEL: "gpt-test",
    });
    expect(config.defaultProvider).toBe("openai");
    expect(config.providers).toStrictEqual({
      copilot: { timeoutMs: 600000 },
      openai: { apiKey: "sk-oai-test", model: "gpt-test" },
    });
    expect(loadConfig({ COUNSEL_COPILOT_MODEL: "gpt-c" }).providers).toStrictEqual({
      copilot: { model: "gpt-c", timeoutMs: 600000 },
    });
  });

  it("COUNSEL_COPILOT_TIMEOUT_MS sets how long a Copilot run may take", () => {
    expect(loadConfig({ COUNSEL_COPILOT_TIMEOUT_MS: "90000" }).providers.copilot.timeoutMs).toBe(90000);
    // An hour at most: a run must end well before the token it started with is renewed, 90 minutes before it expires.
    expect(loadConfig({ COUNSEL_COPILOT_TIMEOUT_MS: "3600000" }).providers.copilot.timeoutMs).toBe(3600000);
    expect(loadConfig({ COUNSEL_COPILOT_TIMEOUT_MS: " " }).providers.copilot.timeoutMs).toBe(600000);
  });

  it("COUNSEL_SECTION_TOKENS sets the prompt length past which a Copilot run reviews the document in sections", () => {
    expect(loadConfig({ COUNSEL_SECTION_TOKENS: "4000" }).providers.copilot).toStrictEqual({
      timeoutMs: 600000,
      sectionTokens: 4000,
    });
    expect(loadConfig({ COUNSEL_SECTION_TOKENS: " " }).providers.copilot).toStrictEqual({ timeoutMs: 600000 });
  });

  it("GitHub sign-in settings come from the environment; GITHUB_TOKEN is kept apart from Copilot's settings", () => {
    const config = loadConfig({
      COUNSEL_GITHUB_CLIENT_ID: "Iv23-test",
      COUNSEL_GITHUB_URL: "http://127.0.0.1:4010",
      COUNSEL_GITHUB_API_URL: "http://127.0.0.1:4010/api",
      GITHUB_TOKEN: "gh-test",
      COUNSEL_SECRET_STORE: "memory",
    });
    expect(config.github).toStrictEqual({
      clientId: "Iv23-test",
      baseUrl: "http://127.0.0.1:4010",
      apiBaseUrl: "http://127.0.0.1:4010/api",
      envToken: "gh-test",
      secretStore: "memory",
    });
    expect(config.providers).toStrictEqual({ copilot: { timeoutMs: 600000 } });
  });

  it.each([
    ["COUNSEL_SECRET_STORE", "file"],
    ["COUNSEL_GITHUB_URL", "github.com"],
    ["COUNSEL_GITHUB_API_URL", "ftp://api.github.com"],
    ["COUNSEL_COPILOT_TIMEOUT_MS", "10 minutes"],
    ["COUNSEL_COPILOT_TIMEOUT_MS", "0"],
    ["COUNSEL_COPILOT_TIMEOUT_MS", "1.5"],
    ["COUNSEL_COPILOT_TIMEOUT_MS", "3600001"],
    ["COUNSEL_COPILOT_TIMEOUT_MS", "2147483648"],
    ["COUNSEL_SECTION_TOKENS", "0"],
    ["COUNSEL_SECTION_TOKENS", "4k"],
    ["COUNSEL_SECTION_TOKENS", "-4000"],
  ])("rejects %s=%s", (name, value) => {
    expect(() => loadConfig({ [name]: value })).toThrow(name);
  });

  it("rejects an unknown COUNSEL_PROVIDER", () => {
    expect(() => loadConfig({ COUNSEL_PROVIDER: "gemini" })).toThrow(/COUNSEL_PROVIDER/);
  });

  it("overrides replace timing fields", () => {
    expect(loadConfig({}, { heartbeatMs: 50, paneDisconnectMs: 100 })).toMatchObject({
      heartbeatMs: 50,
      paneDisconnectMs: 100,
      runRetentionMs: 600000,
    });
  });
});

describe("dev token file", () => {
  let dir: string | undefined;

  afterEach(async () => {
    if (dir) await fs.rm(dir, { recursive: true, force: true });
    dir = undefined;
  });

  it("writes a 0600 file with a 43-char base64url token", async () => {
    dir = await fs.mkdtemp(path.join(testDir, ".tmp-devtoken-"));
    const file = path.join(dir, "nested", "dev-token");
    const token = generateDevToken();
    await writeDevToken(file, token);
    expect(token).toMatch(/^[A-Za-z0-9_-]{43}$/);
    expect(await fs.readFile(file, "utf8")).toBe(token);
    expect((await fs.stat(file)).mode & 0o777).toBe(0o600);
  });

  it("replaces an existing token file with a fresh 0600 token", async () => {
    dir = await fs.mkdtemp(path.join(testDir, ".tmp-devtoken-"));
    const file = path.join(dir, "dev-token");
    await fs.writeFile(file, "stale", { mode: 0o644 });
    const first = generateDevToken();
    const second = generateDevToken();
    await writeDevToken(file, first);
    await writeDevToken(file, second);
    expect(second).not.toBe(first);
    expect(await fs.readFile(file, "utf8")).toBe(second);
    expect((await fs.stat(file)).mode & 0o777).toBe(0o600);
  });

  it("removeDevToken removes only a file that still holds the given token", async () => {
    dir = await fs.mkdtemp(path.join(testDir, ".tmp-devtoken-"));
    const file = path.join(dir, "dev-token");
    await fs.writeFile(file, "someone-else");
    await removeDevToken(file, "mine");
    expect(await fs.readFile(file, "utf8")).toBe("someone-else");
    await writeDevToken(file, "mine");
    await removeDevToken(file, "mine");
    await expect(fs.access(file)).rejects.toThrow();
    await expect(removeDevToken(file, "mine")).resolves.toBeUndefined();
  });
});
