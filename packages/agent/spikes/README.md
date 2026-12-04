# Copilot SDK spike (M0)

A throwaway script that checks whether `@microsoft/copilot-sdk` can be locked down for Counsel.
It is not product code: nothing in `src/` imports it. Each run writes its results to `spikes/out/` (git-ignored).

## Run it

```sh
cp packages/agent/.env.example packages/agent/.env   # then fill in keys and models
npm run spike:sdk -w @counsel/agent -- --provider copilot
npm run spike:sdk -w @counsel/agent -- --provider anthropic
npm run spike:sdk -w @counsel/agent -- --provider openai
```

| Variable | Used by | Notes |
|---|---|---|
| `GITHUB_TOKEN` | `copilot` | A user with a Copilot licence. |
| `COUNSEL_COPILOT_MODEL` | `copilot` | Optional; defaults to the first enabled model from `client.listModels()`. |
| `ANTHROPIC_API_KEY`, `COUNSEL_ANTHROPIC_MODEL` | `anthropic` | Both required for the model checks. |
| `OPENAI_API_KEY`, `COUNSEL_OPENAI_MODEL` | `openai` | Both required for the model checks. |

Values come from `packages/agent/.env` (gitignored; never commit it) or the shell. Options:

- `--tmp-parent <dir>`: where the temporary root is created (default: the OS temp directory).
- `--base-url <url>` (`anthropic`/`openai` only): send model calls to another endpoint, such as a gateway or a
  local stub. The output is marked as overridden; such runs are not evidence about the real provider.

Each run prints a table and writes `spikes/out/<provider>-<timestamp>.json` (gitignored) with the results and
the evidence behind them: advertised tool names, permission requests, executed tools, event counts, errors,
warnings and the disk scan. Nothing printed or saved contains keys, document text or prompts. The exit code is 1
if any check fails.

Without a provider's key (or BYOK model), every check except `start` is **SKIPPED** with "missing key".
The one exception: `diskConfinement` still FAILs if run data leaks outside the root, or the root can't be
deleted.

`session` and `advertisedTools` still run as a *keyless probe*: the session is created with no credentials and
no model call is made. The probe's result goes in the detail ("keyless probe OK: …"), but the check stays
SKIPPED, because a placeholder model isn't gate evidence.

## Checks

| Check | PASS when |
|---|---|
| `start` | `new CopilotClient({ mode: "empty", runtime: RuntimeConnection.forSpawnedStdio({ baseDirectory: tmpRoot, env }) })` starts. |
| `session` | `createSession` succeeds with the lockdown settings below. |
| `advertisedTools` | `session.rpc.tools.getCurrentMetadata()` (after `initializeAndValidate()`), before and after the turns, lists exactly `read_paragraphs` and `propose_edits`. |
| `permissions` | The handler approved nothing but `custom-tool` requests for those two tools, and no other tool executed. |
| `externalToolResult` | `read_paragraphs` answers after a separate 2 s timer resolves it, and `propose_edits` is called with a `find` quoting the 30-day term. |
| `streaming` | At least 2 `assistant.message_delta` events arrive before `session.idle`. |
| `abort` | After the first delta of a long essay, `session.abort()` yields `session.idle` or `abort` within 5 s. |
| `noGitHubAuth` (BYOK only) | The edit turn completes with no GitHub token anywhere and GitHub `isAuthenticated=false`. |
| `diskConfinement` | After `disconnect()` and `stop()`: the canary is in at least one file under the temporary root (otherwise the run is inconclusive and FAILs), and in no file outside it; neither the root's name nor the session id appears in any file outside it; and the root is then deleted. |

## Lockdown settings

- Client: `mode: "empty"`, `runtime.baseDirectory` = the temporary root (it becomes `COPILOT_HOME`), and
  `github.useLoggedInUser: false` (the runtime gets `--no-auto-login`). For `copilot` the token is passed as
  `github.token`; nothing is ever read from `gh`, a keychain or `~/.copilot`.
- Runtime environment: ours minus `GITHUB_TOKEN`, `GH_TOKEN`, `COPILOT_GITHUB_TOKEN`, `ANTHROPIC_API_KEY` and
  `OPENAI_API_KEY`, plus `COPILOT_TELEMETRY_DISABLED=true`. Keys reach the runtime only through options.
- Session: `systemMessage.mode: "replace"`, `tools.availableTools` = the two tool names,
  `permissions.onRequest`, `state: { infiniteSessions: { enabled: true }, enableCrossSessionStore: false }`,
  `github.telemetryEnabled: false`, a fresh `workingDirectory` inside the temporary root, and for BYOK
  `github.capi.enabled: false` with the provider's public endpoint.

## How the disk check avoids false alarms

The check searches `~/.copilot`, the working directory, the OS temp directory and the SDK runtime cache, looking
only at files modified since the spike started.

- **Baseline.** Other Copilot CLI sessions on the machine may already mention the canary (for example, a session
  that read this task). At start the spike counts the canary in files modified in the previous 24 hours. A file
  counts as a leak only if it is new or its count grew.
- **Run marker and session id.** The temporary root's random name and the session id are unique to the run, so
  any file outside the root that contains either is a FAIL, whatever the baseline. The detail also reports how
  many `~/.copilot` files changed during the run.
- If a canary hit is in a Copilot CLI file such as `~/.copilot/session-store.db-wal`, with no run marker or
  session id, it is probably another Copilot CLI session writing its own history. Close those sessions and rerun.
- The canary is built at runtime, so neither the script nor tsx's compile cache in the temp directory contains it.
- The search is for UTF-8 text; content written compressed or encrypted would not be found.
