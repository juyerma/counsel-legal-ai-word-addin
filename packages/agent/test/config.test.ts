import fs from "node:fs/promises";
import path from "node:path";
import { fileURLToPath } from "node:url";
import { afterEach, describe, expect, it } from "vitest";
import { generateDevToken, removeDevToken, writeDevToken } from "../src/auth/devToken";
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
      providers: {},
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

  it("a provider entry exists only when its key (and, for Anthropic/OpenAI, its model) is set", () => {
    const config = loadConfig({
      COUNSEL_PROVIDER: "openai",
      GITHUB_TOKEN: "gh-test",
      COUNSEL_COPILOT_MODEL: "",
      ANTHROPIC_API_KEY: "sk-ant-test",
      COUNSEL_ANTHROPIC_MODEL: "",
      OPENAI_API_KEY: "sk-oai-test",
      COUNSEL_OPENAI_MODEL: "gpt-test",
    });
    expect(config.defaultProvider).toBe("openai");
    expect(config.providers).toStrictEqual({
      copilot: { token: "gh-test" },
      openai: { apiKey: "sk-oai-test", model: "gpt-test" },
    });
    expect(loadConfig({ GITHUB_TOKEN: "gh-test", COUNSEL_COPILOT_MODEL: "gpt-c" }).providers).toStrictEqual({
      copilot: { token: "gh-test", model: "gpt-c" },
    });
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
