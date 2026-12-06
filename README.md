# Counsel

An AI legal-redlining add-in for Word (Outlook later). The task pane talks to a local agent service: when you
send, it captures the whole document and sends it with the run. This milestone (M1) runs an "Ask" round trip
with a scripted mock model; real providers arrive later.

| Package | What it is |
|---|---|
| `packages/shared` | Contracts (runs, snapshots, events) and the SSE encoder/parser |
| `packages/agent` | Agent service (Fastify) on `http://127.0.0.1:4000` |
| `packages/office-gateway` | Office.js document access (snapshot capture, citation selection), and the fake Word document used in fake mode |
| `packages/taskpane` | Task pane (React + Fluent UI, Vite) on `https://localhost:3000` |
| `packages/e2e` | Playwright end-to-end tests |

## Prerequisites

- Node ≥ 22.12
- For Word: Microsoft Word on Mac (desktop)

```sh
npm install
```

## Run in a browser (fake mode)

```sh
npm run dev:fake
```

Open <https://localhost:3000/word.html?fake=1> and accept the self-signed certificate. Fake mode replaces Word
with an in-memory copy of the Northwind Supply MSA (`test-docs/northwind-supply-msa.docx`), and the agent answers
with its mock runner. Its scenarios are `happy` (the default),
`slow` (a slow answer, to try Stop) and `error` (the run fails after its first step); add `&scenario=slow` or
`&scenario=error` to the URL to try them (fake mode only).

`dev:fake` sets `COUNSEL_INSECURE=1` with POSIX shell syntax (macOS, Linux).

## Run in Word on Mac

Once, trust the Office dev certificate (asks for your password):

```sh
npx office-addin-dev-certs install
```

Then start the agent and the pane, and sideload the add-in into Word:

```sh
npm run dev
npx office-addin-debugging start packages/taskpane/manifests/word.xml desktop --app word
```

In Word, open a document and choose **Home → Counsel**.

For a sample to try, `npm run fixtures:docx` writes `test-docs/northwind-supply-msa.docx`, a supply agreement
generated from the gateway's `northwindMsa` fixture (the .docx itself isn't committed).

If Word on the web, Edge or Chrome still rejects `https://localhost` (`ERR_CERT_AUTHORITY_INVALID`), the CA is in
the login keychain without trust settings. Trust it explicitly:

```sh
security add-trusted-cert -r trustRoot -k ~/Library/Keychains/login.keychain-db ~/.office-addin-dev-certs/ca.crt
```

To run in Word on the web instead, start `npm run dev`, open a document, choose **Home → Add-ins → Advanced… →
Upload My Add-in** and pick `packages/taskpane/manifests/word.xml`. Counsel then sits under **Home → More Options (…)**.

The pane proxies `/api` to the agent, so both share one origin. The agent writes a fresh dev token to
`.counsel/dev-token` at every start, and the pane picks it up from `/config.json`, which serves it only while the
agent accepts it. If the agent stops or restarts, the pane says so; select **Retry** once it's running again.

## Keys

Provider keys go in `packages/agent/.env` (gitignored; never commit it). Start from the template:

```sh
cp packages/agent/.env.example packages/agent/.env
```

Only the `mock` provider runs today; real providers (GitHub Copilot, Anthropic, OpenAI) arrive later. The
Copilot SDK spike uses the same keys:

```sh
npm run spike:sdk -w @counsel/agent -- --provider <copilot|anthropic|openai>
```

See [`packages/agent/spikes/README.md`](packages/agent/spikes/README.md).

## Checks

```sh
npm test            # Vitest, every package except e2e
npm run typecheck
npm run lint
npm run e2e         # Playwright, Chromium; starts `npm run dev:fake` (outside CI, reuses a running dev server)
```

Before the first `npm run e2e`, install the browser: `npx playwright install chromium`.

## Docs

- [Platform probe](probe/README.md): a throwaway add-in that checks Office API behaviour on each client
