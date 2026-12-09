# Development guide

The operational detail behind the [README](../README.md): running Counsel in a browser and in Word, trying each
agent, how threads are saved, keys, and the checks.

| Package | What it is |
|---|---|
| `packages/shared` | Contracts (runs, snapshots, events, suggestions, threads) and the SSE encoder/parser |
| `packages/agent` | Agent service (Fastify) on `http://127.0.0.1:4000`; saves threads under `.counsel/threads/` |
| `packages/office-gateway` | Office.js document access (snapshot capture, citation selection, the edit engine), and the fake Word document used in fake mode |
| `packages/taskpane` | Task pane (React + Fluent UI, Vite) on `https://localhost:3000` |
| `packages/e2e` | Playwright end-to-end tests |

## Prerequisites

- Node.js 22.13 or later (CI runs Node 24)
- For Word: Word for Mac (desktop) or Word on the web

```sh
npm install
```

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

## Keys

Provider keys go in `packages/agent/.env` (gitignored; never commit it). Start from the template:

```sh
cp packages/agent/.env.example packages/agent/.env
```

The pane's **Settings** (the gear at the end of its header) choose the runner of each run it sends, kept on this
machine: **Mock (no AI, scripted)**, the default, or **GitHub Copilot**, and its model (**Default** names none).
Copilot needs the service signed in to GitHub: **Sign in with GitHub** under it in Settings shows a one-time code to
enter on GitHub, and the service keeps the sign-in in the OS keychain; a `GITHUB_TOKEN` in `.env` is used instead
when set. `COUNSEL_PROVIDER` (`mock` when unset) is the runner of requests that name none. For Copilot,
`COUNSEL_COPILOT_MODEL` picks the model of runs that name none (the runtime's default when empty) and
`COUNSEL_COPILOT_TIMEOUT_MS` how long a run may take (ten minutes when empty). A document whose prompt would run past
`COUNSEL_SECTION_TOKENS` tokens (when empty, 60% of the model's prompt limit, or 64,000 when that isn't known) is
reviewed in sections, at most three at once, then checked for missing clauses. The Copilot SDK spike uses the same
keys:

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
own servers, never a running dev server (stop it first: they share ports 3000 and 4000), and a stub GitHub on port
4010; with `CI=1` it also writes an HTML report to `packages/e2e/playwright-report/`. The servers it starts save their
threads in `.counsel/e2e-threads/`, which each run clears first, so your own `.counsel/threads/` is left alone. Their
agent runs the mock unless a test chooses Copilot, and signs in to the stub instead of GitHub: it ignores
`GITHUB_TOKEN`, keeps the sign-in in memory rather than your keychain, and has the stub as its proxy, which forwards
nothing, so nothing it starts reaches GitHub or Copilot.

CI (`.github/workflows/ci.yml`) runs the same commands on every push and pull request to `main`: `npm ci`, then
typecheck, lint and unit tests in one job, and the Playwright tests in another, which uploads the report and traces
when a test fails.
