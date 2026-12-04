import { randomBytes } from "node:crypto";
import fs from "node:fs/promises";
import path from "node:path";

/** A fresh 32-byte base64url token. */
export function generateDevToken(): string {
  return randomBytes(32).toString("base64url");
}

/** Writes `token` to `file` as a freshly created 0600 file. */
export async function writeDevToken(file: string, token: string): Promise<void> {
  await fs.mkdir(path.dirname(file), { recursive: true, mode: 0o700 });
  // writeFile's mode only applies when it creates the file, so drop any previous token and create exclusively.
  await fs.rm(file, { force: true });
  await fs.writeFile(file, token, { mode: 0o600, flag: "wx" });
}

/** Removes `file` only while it still holds `token`, so another instance's token is never deleted. */
export async function removeDevToken(file: string, token: string): Promise<void> {
  let current: string;
  try {
    current = await fs.readFile(file, "utf8");
  } catch (error) {
    if ((error as NodeJS.ErrnoException).code === "ENOENT") return;
    throw error;
  }
  if (current === token) await fs.rm(file, { force: true });
}
