import { z } from "zod";

/**
 * Where the service's GitHub sign-in stands. `env` means a `GITHUB_TOKEN` in the service's settings is used and the
 * pane can't sign in or out. Tokens and device codes never appear here; the user code is the one the lawyer types.
 */
export const GitHubAuthStatus = z.object({
  state: z.enum(["signed_out", "pending", "signed_in", "env"]),
  login: z.string().max(100).optional(),
  /** Pending only. */
  userCode: z.string().max(20).optional(),
  /** Pending only. */
  verificationUri: z.url().optional(),
  /** Pending only: when the code expires. */
  expiresAt: z.iso.datetime().optional(),
  /** Signed out after an attempt that didn't succeed. */
  error: z.enum(["denied", "expired", "failed"]).optional(),
  /** Signed in: false when the keychain couldn't be used, so the sign-in lasts until the service restarts. */
  saved: z.boolean().optional(),
  /** `env` only: GitHub refused `GITHUB_TOKEN`. It stays refused until the service restarts. */
  rejected: z.boolean().optional(),
});
export type GitHubAuthStatus = z.infer<typeof GitHubAuthStatus>;
