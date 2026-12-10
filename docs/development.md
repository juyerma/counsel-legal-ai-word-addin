# Development guide

The operational detail behind the [README](../README.md): running Counsel in a browser and in Word, trying each
agent, how threads are saved, real models through GitHub Copilot, and the checks.

| Package | What it is |
|---|---|
| `packages/shared` | Contracts (runs, snapshots, events, suggestions, threads) and the SSE encoder/parser |
| `packages/agent` | Agent service (Fastify) on `http://127.0.0.1:4000`, with the mock and GitHub Copilot runners; saves threads under `.counsel/threads/` |
| `packages/office-gateway` | Office.js document access (snapshot capture, citation selection, the edit engine), and the fake Word document used in fake mode |
| `packages/taskpane` | Task pane (React + Fluent UI, Vite) on `https://localhost:3000` |
| `packages/e2e` | Playwright end-to-end tests, with a stub GitHub to sign in to |

## Prerequisites

- Node.js 22.13 or later (CI runs Node 24)
- For Word: Word for Mac (desktop) or Word on the web

```sh
npm install
```

The lockfiles name packages by version and integrity hash, not by registry URL (`omit-lockfile-registry-resolved` in
`.npmrc`), so installs use whichever npm registry you have configured.

## Run in a browser (fake mode)

```sh
npm run dev:fake
```

Open <https://localhost:3000/word.html?fake=1> and accept the self-signed certificate. Fake mode replaces Word
with an in-memory copy of the Northwind Supply MSA (`test-docs/northwind-supply-msa.docx`); open
<https://localhost:3000/word.html?fake=1&doc=nda> for the Harbor Lane mutual NDA (`test-docs/harbor-lane-nda.docx`)
instead. The tab keeps each fake document as you leave it, with its tracked changes, comments and matter: reloading
the page reopens it like a saved document. To start again from a clean sample, add `&fresh=1`
(<https://localhost:3000/word.html?fake=1&fresh=1>); it replaces what the tab kept for that document, on every load
that has it, so leave it out to keep your changes across reloads. The agent answers with its mock runner. Its
scenarios are `happy` (the default), `slow` (a slow answer, to try Stop) and `error` (the run fails after its first
step); add `&scenario=slow` or `&scenario=error` to the URL to try them (fake mode only).

Fake mode has no document to look at; in the browser console, `__counselFake` shows it (for example
`__counselFake.paragraphText("nw-payment")` or `__counselFake.trackedChanges("nw-payment")`).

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

For samples to try, `npm run fixtures:docx` writes `test-docs/northwind-supply-msa.docx`, a supply agreement, and
`test-docs/harbor-lane-nda.docx`, a mutual NDA, generated from the gateway's `northwindMsa` and `mutualNda` fixtures
(the .docx files themselves aren't committed). Word ends the NDA with an empty paragraph after its signature table,
which the fixture doesn't have.

If Word on the web, Edge or Chrome still rejects `https://localhost` (`ERR_CERT_AUTHORITY_INVALID`), the CA is in
the login keychain without trust settings. Trust it explicitly:

```sh
security add-trusted-cert -r trustRoot -k ~/Library/Keychains/login.keychain-db ~/.office-addin-dev-certs/ca.crt
```

## Run in Word on the web

Start `npm run dev`, open a document stored in OneDrive or SharePoint, choose **Home → Add-ins → Advanced… →
Upload My Add-in** and pick `packages/taskpane/manifests/word.xml`. Counsel then sits under **Home → More Options
(…)**.

## How the pane reaches the service

The pane proxies `/api` to the agent, so both share one origin. The agent writes a fresh dev token to
`.counsel/dev-token` at every start, and the pane picks it up from `/config.json`, which serves it only while the
agent accepts it. If the agent stops or restarts, the pane says so above the composer and keeps your thread; select
**Retry** once it's running again.

## The pane: Threads, Agents and Library

Three tabs sit at the bottom of the pane. Switching keeps what each holds: the thread, the draft in the composer
and a Library search.

- **Threads** is the conversation. Ask a question, or type `@` (or select **+**) to pick an agent or a Library
  document. A picked agent fills in its starter prompt; picked documents become chips and go with the message as
  its sources (up to 10). Backspace in an empty prompt removes the last chip. **Stop**, or Esc, stops a run. The
  header's **History** button lists your saved threads (see below).
- **Agents** lists the five Word agents, with search, the filters All, Starred, Word and Outlook, stars and
  Recently used. Select an agent for its details (what it does, what it needs, your runs) and two tabs:
  **Instructions**, and **Activity**, the threads it ran in, newest first, each opening in Threads. **Run agent**
  puts it in the composer. Stars, run counts and last-used times stay in the pane's local storage.
- **Library** holds the firm's documents (on the mock, 15 across three matters and the firm). Search it (each
  result's snippet shows the matching words in bold), narrow it with one of **This matter**, **Precedents**,
  **Playbooks** or **Clause bank**, select a result to preview it, and **Add** it to the composer as a source.

**The matter.** The header's matter button (**Matter: No matter** in a new document) sets the document's matter:
Northwind · Supply MSA, Harbor Lane · Mutual NDA or Contoso · Logistics services. Counsel saves the matter's id in
the document's settings (and, after its first run, a random document key; see
[Saved threads and History](#saved-threads-and-history)), so the choice travels with the document. The matter
drives the Library's **This matter** filter and goes with each run.

**Clarifying questions.** An agent can stop to ask you something. A question card rises above the composer, one
question at a time ("1 of 2"): pick an option (↑, ↓ and Enter work too), type an answer where the question allows
one, or **Skip**. Esc in the card skips the question and never stops the run; the close button skips them all. Your
answers stay listed in the run. Counsel never answers for you: a skipped question chooses nothing. An agent that
needs a source you haven't attached asks which Library document to use, offering first the documents that back its
checks, then the others; within each, the matter's documents and the firm's (every matter's when there's no matter),
newest first. Skip that question, or have no document of that kind, and the run ends saying what it needs. Pick a
document that backs none of its checks and it says so rather than that the draft already matches.

**New paragraphs and deletions.** Besides edits and flags, an agent can draft a whole new paragraph or propose
deleting one. The row shows where a new paragraph goes ("After “…”") with its text underlined, or the paragraph to
delete struck through. Apply writes a new paragraph as a tracked insertion right after (or before) its anchor, with
the anchor's style and numbering (after 10.2 it becomes 10.3), and a deletion as a tracked deletion; **Reject this
run** takes both back. A new paragraph that would go after the document's last paragraph or next to a table isn't
written: use **Copy**. If the paragraph is already there (an earlier Apply landed), Apply shows a conflict rather
than add a second copy.

## Saved threads and History

The agent service saves every thread on this machine as JSON under `.counsel/threads/` (git-ignored), one
`<uuid>.json` file per thread; set `COUNSEL_THREADS_DIR` to keep them elsewhere. A thread holds its runs (steps,
Counsel's answers and citations, your answers to its questions) and each suggestion with its status and what Apply
wrote. The only document text in it is the text of the paragraphs suggestions target (before and after Apply),
quotes, prompts and answers; snapshots of the document are never saved. Counsel also saves a random document key in
the document's settings (`counsel.docKey`, next to the matter), so it knows which threads belong to the document.
The key is document metadata: the document's first run writes it (so Word counts the document as changed), and it
goes wherever the document goes. If you scrub documents' metadata before sending them out, include it.

Select **History** (the clock at the left of the header) to see them: **This document** first (every thread of this
document, however many newer ones there are), then **Recent** ones from other documents, newest first, each with its
run count and when it last changed. Select a thread to open it: its runs come back with each suggestion's status, so
Apply, Show, Copy and **Reject this run** keep working after you close the pane or the document. Expect Word to give
the paragraphs new ids when the document reopens (Microsoft documents a paragraph's id as differing across
sessions): Apply, the highlights, Show, citation chips and Reject this run find each paragraph again by its exact
text. A paragraph Counsel deleted is found by the text marked as deleted, and a citation chip by its quote where
the document has it once. If that's ambiguous, a suggestion is a conflict and nothing is written, and Show says
"Counsel can't find this text in the document now." Delete a thread with its bin button: Counsel asks first; the
changes you applied stay in the document as tracked changes, and Counsel can no longer reject them for you. **Back
to the thread**, or Esc, closes History. While a run, Apply or Reject this run is in progress, threads can't be
opened and the open one can't be deleted.

Apply and Reject this run work without the service, and the statuses they save wait in the pane while it's gone.
If the service restarted or can't be reached, the pane says so and offers **Retry** (in the thread, or in History
or Activity when their list can't load); once Retry finds the service, the waiting statuses are saved. Close the
pane before that and they're lost: the thread reopens with those rows as they were saved.

In fake mode, reloading the page stands in for reopening the document (the tab keeps it), and
`__counselFake.renumber()` in the browser console gives every paragraph a new id, as reopening it in Word is
expected to.

An agent's **Activity** tab (Agents → the agent) lists the threads it ran in, newest run first, and opens one in
Threads.

## Try the Term Sheet Conformer

The Term Sheet Conformer conforms a draft to an agreed term sheet. With none attached, it asks which term sheet
from the Library to use.

- In a browser: run `npm run dev:fake` and open <https://localhost:3000/word.html?fake=1>.
- In Word: run `npm run fixtures:docx`, open the sample it writes, `test-docs/northwind-supply-msa.docx` (not
  committed), and open Counsel as above.

In the composer, type `@conform`, press Enter to pick **Term Sheet Conformer** (its starter prompt fills in), then
press Enter to send. It asks which term sheet to use: pick **Term Sheet v3**. Expect its steps, a short answer and
three suggestions:

- **Payment terms to Net 45**: in 5.2, "thirty (30)" becomes "forty-five (45)".
- **Renewal isn't in the term sheet**: a flag on 4.2; its **Add comment** button adds a comment.
- **Cap liability at 12 months' fees**: in 9.1, "six (6)" becomes "twelve (12)".

Nothing changes until you apply. In Word, the text each pending suggestion targets is highlighted. **Apply all**
(or **Apply** on an edit, **Add comment** on the flag) writes the edits as tracked changes and the flag as a
comment; **Discard** sets one aside and **Undo** brings it back. If you edit the paragraph after Counsel read it,
Apply keeps your edit; if you changed the very words an edit targets, it shows a conflict and offers **Apply to
current text**. **Reject this run** takes back Counsel's changes and comments and keeps your own edits.

The mock's scenarios apply to agents too: `happy` (the default), `slow` (`&scenario=slow`, to try Stop) and
`error` (`&scenario=error`).

## Try the other agents

Four more agents run on the mock against the samples, in a browser or in Word as above. Pick each with `@` and
send its starter prompt.

- **NDA Review** reviews an NDA against an NDA playbook. Open the NDA
  (<https://localhost:3000/word.html?fake=1&doc=nda>, or `test-docs/harbor-lane-nda.docx` in Word). In the Library
  tab, search "nda playbook" and **Add** Mutual NDA playbook, then type `@nda` and pick NDA Review. Expect three
  suggestions: survival to five years, termination notice to 30 days, and a flag on New York law, which the
  playbook accepts only as a fallback. Without a playbook attached, it asks which one to use, listing Mutual NDA
  playbook first.
- **Document Review** reads the document on its own terms and needs no source. On the Northwind MSA it defines
  "Parties", flags an undefined "confidential information" and drafts a notices clause after the entire-agreement
  clause.
- **Clause Benchmarking** compares the key clauses with the firm's clause bank. It asks which clause bank to use
  (pick **Clause bank (2026)**; the 2022 one is superseded) and which side the firm acts for, and its suggestions
  follow your answers: it drafts a termination for convenience clause, and for the customer it also deletes the
  late-payment interest clause. Skip the clause bank question and it says it needs one; skip the side question and
  it leaves out the side's liability cap and the deletion.
- **Key Terms Summary** lists the document's key terms, each with a citation chip that selects its paragraph. It
  changes nothing.

## Real models through GitHub Copilot

The mock is the default runner and needs nothing. To run the agents on real models, the agent service signs in to
GitHub and runs each agent through GitHub Copilot. Its settings go in `packages/agent/.env` (gitignored; never commit
it) or in the service's environment, which wins over the file. An empty value counts as unset, and a malformed
number, URL or choice stops the service at start, naming the variable. Start from the template:

```sh
cp packages/agent/.env.example packages/agent/.env
```

| Variable | When empty | What it sets |
|---|---|---|
| `GITHUB_TOKEN` | the pane's sign-in | A GitHub token for Copilot runs, used instead of the pane's sign-in (see below) |
| `COUNSEL_GITHUB_CLIENT_ID` | Counsel's own GitHub App | The GitHub App the pane signs in to (see [Your own GitHub App](#your-own-github-app)) |
| `COUNSEL_SECRET_STORE` | `keychain` | Where the sign-in is kept: `keychain` (the OS keychain) or `memory` (until the service stops) |
| `COUNSEL_COPILOT_MODEL` | Copilot's default | The model of Copilot runs that name none |
| `COUNSEL_COPILOT_TIMEOUT_MS` | `600000` (ten minutes) | How long a Copilot run may take, in milliseconds: at most `3600000` (an hour), so a run ends before the token it started with expires |
| `COUNSEL_SECTION_TOKENS` | from the model | Past how many tokens a run's prompt is reviewed in sections (see [Long documents](#long-documents)) |
| `COUNSEL_PROVIDER` | `mock` | The runner of requests that name none; the pane always names one |

### Choosing the runner and the model

The pane's **Settings** (the gear at the end of its header) choose the runner of each run the pane sends: **Mock (no
AI, scripted)**, the default, or **GitHub Copilot**. The choice is kept on this machine, in the pane's local storage,
never in the document, and a change made during a run applies to the next one. Choosing GitHub Copilot while the
service isn't signed in says "Copilot needs you to sign in first.", with **Sign in with GitHub** under it.

With GitHub Copilot chosen, **Model** lists the models Copilot reports for the signed-in account (the service keeps
the list for ten minutes), plus `COUNSEL_COPILOT_MODEL` if Copilot doesn't list it. **Default** names no model, so a
run uses `COUNSEL_COPILOT_MODEL`, or Copilot's own default when that's empty. Copilot may report no models at all (it
reported none during development); then the list holds only **Default**, and `COUNSEL_COPILOT_MODEL` when set. When
Copilot does list models, the service refuses a run that names one it doesn't list, before anything starts, and a
saved choice the list no longer has goes back to **Default** when Settings opens.

### Signing in

**Sign in with GitHub** starts GitHub's device flow. The pane shows a one-time code, with **Copy code** and **Open
GitHub**: enter the code on GitHub and approve Counsel. The pane waits ("Waiting for you to approve…"), then shows
"Signed in as" and your GitHub login. The account needs a GitHub Copilot subscription: Copilot runs on the signed-in
user's own subscription.

For now, Counsel's own GitHub App accepts only its author's account. To sign in with yours,
[register your own GitHub App](#your-own-github-app) and set `COUNSEL_GITHUB_CLIENT_ID`.

GitHub gives the service a user token that lasts eight hours, and a refresh token. The service renews the token when
less than 90 minutes remain, with no client secret, so a run never starts on a token about to expire. When GitHub
turns the refresh token down (it expired), the service signs out, and the next Copilot run says "Copilot isn't signed
in on this machine. Sign in from Settings."

If you revoke Counsel's access on GitHub, the service learns of it at the next Copilot run or model listing, when
Copilot refuses the token. It then renews the token once. If GitHub won't renew it, or Copilot refuses the renewed
token too, the service signs out and the run says "Copilot isn't signed in on this machine. Sign in from Settings.";
if the renewal works, the run says "GitHub renewed Counsel's sign-in. Try again."; if GitHub can't be reached, the
sign-in stays and the run says "Counsel couldn't reach Copilot. Check your connection and try again." Settings never
shows you signed in once the service knows the sign-in can't work. **Sign out** forgets the sign-in on this machine;
it doesn't revoke it on GitHub.

The service keeps the sign-in (the two tokens, when they expire, and your login) as one item in the OS keychain:
the macOS Keychain, Windows Credential Manager or the Linux Secret Service, under the service name `Counsel` and the
account `github`. It never leaves the service: no route, event or log carries a token or the device code, logs leave
out the one-time code and your login, and the pane learns only the sign-in's state, the one-time code while it
waits, and your login. macOS may ask once whether the service may use the keychain. The service reads the saved
sign-in only once, so if you deny it, restart the service to be asked again. If the keychain can't be used at all,
the sign-in lasts until the service stops, and Settings says "Counsel couldn't save the sign-in on this machine; it
lasts until the service restarts." `COUNSEL_SECRET_STORE=memory` chooses that on purpose (the end-to-end tests do),
without the notice. **Sign out** deletes the item.

### `GITHUB_TOKEN`, for CI and headless machines

When `GITHUB_TOKEN` is set, Copilot runs use it and the pane's sign-in isn't used: Settings shows "Using
GITHUB_TOKEN from the service's settings" in place of **Sign in with GitHub** and **Sign out**. It must be a token
for an account with GitHub Copilot, such as the one `gh auth token` prints once the GitHub CLI is signed in. The
service doesn't renew it and never writes it anywhere. Once Copilot refuses it, Settings adds "GitHub refused this
token. Replace GITHUB_TOKEN in the service's settings." under that line, and Copilot runs fail at once with "GitHub
refused GITHUB_TOKEN. Replace it in the service's settings.", until you replace it and restart the service. Remove
it, and restart the service, to sign in from the pane again. CI itself needs no token: it runs only the mock.

### Your own GitHub App

The pane signs in to Counsel's own GitHub App unless `COUNSEL_GITHUB_CLIENT_ID` names another. To register yours:

1. On GitHub, open **Settings → Developer settings → GitHub Apps → New GitHub App**.
2. Give it a name and a homepage URL. Leave the callback URL empty: the device flow needs none.
3. Turn on **Expire user authorization tokens** (the service renews them) and **Enable Device Flow**.
4. Under **Webhook**, clear **Active**.
5. Under **Permissions → Account permissions**, set **Copilot Requests** to **Read-only** where GitHub lists it, and
   leave everything else at **No access**. That is how Counsel's own app is registered. Counsel itself asks GitHub
   only who signed in (`GET /user`) and hands the token to Copilot.
6. Under **Where can this GitHub App be installed?**, choose **Any account** if anyone but you will sign in with it:
   GitHub lets only a private app's owner (for an organization's app, its members) authorize it.
7. Create the app and copy its **Client ID** (not the App ID). Don't generate a client secret: Counsel never uses
   one.
8. Sign out in Settings, set `COUNSEL_GITHUB_CLIENT_ID=<client id>` in `packages/agent/.env`, and restart the
   service.

### What a Copilot run shows

A Copilot run's steps read "Read the whole document · n paragraphs", "Thinking" and, once it proposes something,
"Drafting suggestions". **Stop** ends it. Text selected in Word when you send tells Copilot which paragraphs you mean:
the prompt names them by id after the document, and asks Copilot to focus on them unless your message says
otherwise, so "tighten this" works on the clause you selected. In a run (and in each section of a long document)
Copilot may make 60 tool calls and 40 suggestions; past those, Counsel's tools refuse and ask Copilot to finish its
answer. A run still going after `COUNSEL_COPILOT_TIMEOUT_MS` (counted from when Copilot starts, after any question
about sources) is stopped and fails with "Counsel read as much as it could. Select a section to go further." Other
failures say what to do:

- "Copilot isn't signed in on this machine. Sign in from Settings." The service isn't signed in, or it signed out
  because GitHub wouldn't renew a token Copilot refused (see [Signing in](#signing-in)).
- "GitHub renewed Counsel's sign-in. Try again." Copilot refused the token and the service renewed it.
- "GitHub refused GITHUB_TOKEN. Replace it in the service's settings." Copilot refused the `GITHUB_TOKEN` the service
  runs with.
- "This GitHub account can't use Copilot. Check its Copilot subscription or your organization's policy." Copilot
  answered 403: the account has no Copilot access, or a policy blocks it. Signing in again won't help.
- "You've reached your Copilot request limit. Try again later or check your Copilot plan." The account has used up
  its Copilot requests (402).
- "Copilot is busy right now. Try again in a minute." Copilot is rate-limiting the account.
- "Counsel couldn't reach Copilot. Check your connection and try again." The network failed, or the sign-in
  couldn't be renewed for now.

Stopping the service mid-run ends the run as one the pane lost the service for: the pane says so and offers
**Retry**.

Every suggestion passes the same checks as the mock's. A document, or a source (attached, or chosen when the agent
asks for one), holding text that looks like instructions to an AI gets a warning at the top of the run, once the
run's sources are settled.

### Long documents

The service estimates a run's prompt at four characters a token. When the whole prompt (Counsel's instructions, the
document, its sources and the thread's earlier runs) would take more than the limit, the document is reviewed in
sections: up to 120 paragraphs each, starting at a top-level clause, at most three sections at once, each shown as
"Reviewing section i of n". A last pass, "Checking for missing clauses", reads the document's outline (every
heading, and the first 12 words of other paragraphs) and may only draft new paragraphs and cite. The limit is
`COUNSEL_SECTION_TOKENS` when set; otherwise 60% of the model's prompt limit, when the run names a model and Copilot
reports a limit for it; otherwise 64,000 tokens. A document of 120 paragraphs or fewer is always reviewed whole. With
text selected, only the sections that hold selected paragraphs are reviewed, each told which of its paragraphs you
selected, and the pass for missing clauses is skipped: you asked about the selection, not the whole document. To see
sections without a very long document, set a low limit, such as `COUNSEL_SECTION_TOKENS=4000`, and run Document
Review on a document of a few hundred paragraphs.

### The Copilot SDK spike

The Copilot SDK spike that checked the lockdown reads `GITHUB_TOKEN` for `copilot`, and the providers' keys and
models (`ANTHROPIC_API_KEY` and `COUNSEL_ANTHROPIC_MODEL`, `OPENAI_API_KEY` and `COUNSEL_OPENAI_MODEL`) for the
others, from the same `.env`:

```sh
npm run spike:sdk -w @counsel/agent -- --provider <copilot|anthropic|openai>
```

See [`packages/agent/spikes/README.md`](../packages/agent/spikes/README.md).

## Checks

```sh
npm test            # Vitest, every package except e2e
npm run typecheck
npm run lint
npm run e2e         # Playwright, Chromium; starts `npm run dev:fake` and a stub GitHub
```

Before the first `npm run e2e`, install the browser: `npx playwright install chromium`. Playwright always starts its
own servers, never a running dev server (stop it first: they share ports 3000 and 4000), and a stub GitHub on
`127.0.0.1:4010`, so those three ports must be free; with `CI=1` it also writes an HTML report to
`packages/e2e/playwright-report/`. The servers it starts save their threads in `.counsel/e2e-threads/`, which each run
clears first, so your own `.counsel/threads/` is left alone.

The end-to-end tests never reach GitHub or Copilot. Playwright starts the agent with settings that win over
`packages/agent/.env`: `COUNSEL_PROVIDER=mock`, so runs that name no runner get the mock;
`COUNSEL_GITHUB_URL` and `COUNSEL_GITHUB_API_URL` pointed at the stub (normally `https://github.com` and
`https://api.github.com`), so the pane's sign-in goes through the stub's device flow; `COUNSEL_SECRET_STORE=memory`,
so the sign-in never touches your keychain; `GITHUB_TOKEN=""`, so a token in your `.env` or environment is ignored;
and the stub as the agent's HTTP and HTTPS proxy (`localhost` and `127.0.0.1` excepted). The stub refuses to forward
anything, so what the agent starts once signed in, such as the Copilot runtime that lists the models, can't reach
GitHub or Copilot either. It counts the tunnels it refuses, and the sign-in test checks that the count rises once
Settings lists the models, which shows the runtime's traffic went to the stub. The stub approves each code on its
second poll, signs in as a fixed test account and answers 404 to anything else but its own
`/__stub/refused-tunnels`.

CI (`.github/workflows/ci.yml`) runs the same commands on every push and pull request to `main`: `npm ci`, then
typecheck, lint and unit tests in one job, and the Playwright tests in another, which uploads the report and traces
when a test fails.
