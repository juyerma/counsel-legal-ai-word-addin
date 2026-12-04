import { randomBytes } from "node:crypto";
import fs from "node:fs/promises";
import path from "node:path";

/** Writes a fresh 32-byte base64url token to `file` (mode 0600) and returns it. */
export async function createDevToken(file: string): Promise<string> {
  const token = randomBytes(32).toString("base64url");
  await fs.mkdir(path.dirname(file), { recursive: true, mode: 0o700 });
  // writeFile's mode only applies when it creates the file, so drop any previous token and create exclusively.
  await fs.rm(file, { force: true });
  await fs.writeFile(file, token, { mode: 0o600, flag: "wx" });
  return token;
}
