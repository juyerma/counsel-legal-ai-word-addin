import fs from "node:fs";
import path from "node:path";
import { fileURLToPath } from "node:url";
import { createThreadStore, type ThreadStore, type ThreadStoreDeps } from "../../src/threads/threadStore";

const testDir = path.resolve(path.dirname(fileURLToPath(import.meta.url)), "..");

export interface TempThreads {
  dir: string;
  store: ThreadStore;
  /** Removes the directory; call it once the app using the store has closed, so no write lands afterwards. */
  remove(): void;
}

/** A thread store over a fresh `test/.tmp-threads-*` directory. */
export function tempThreads(log: ThreadStoreDeps["log"] = { warn: () => undefined }): TempThreads {
  const dir = fs.mkdtempSync(path.join(testDir, ".tmp-threads-"));
  return {
    dir,
    store: createThreadStore({ dir, log }),
    remove: () => fs.rmSync(dir, { recursive: true, force: true }),
  };
}
