# Counsel

An AI legal-redlining add-in for Word (Outlook later). The task pane talks to a local agent service: when you
send, it captures the whole document and sends it with the run. This milestone (M3, part 1) runs on a scripted
mock model. The pane has three tabs: **Threads**, where you ask a question or pick an agent with `@`, answer its
clarifying questions and apply its suggestions as tracked changes; **Agents**; and the **Library** of firm
documents you attach as sources. Real providers arrive later (GitHub Copilot in M4).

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
with an in-memory copy of the Northwind Supply MSA (`test-docs/northwind-supply-msa.docx`); open
<https://localhost:3000/word.html?fake=1&doc=nda> for the Harbor Lane mutual NDA (`test-docs/harbor-lane-nda.docx`)
instead. The tab keeps each fake document as you leave it, with its tracked changes, comments and matter: reloading
the page reopens it like a saved document. Add `&fresh=1` to start again from the sample. The agent answers with
its mock runner. Its scenarios are `happy` (the default), `slow` (a slow answer, to try Stop) and `error` (the run
fails after its first step); add `&scenario=slow` or `&scenario=error` to the URL to try them (fake mode only).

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

To run in Word on the web instead, start `npm run dev`, open a document, choose **Home → Add-ins → Advanced… →
Upload My Add-in** and pick `packages/taskpane/manifests/word.xml`. Counsel then sits under **Home → More Options (…)**.

The pane proxies `/api` to the agent, so both share one origin. The agent writes a fresh dev token to
`.counsel/dev-token` at every start, and the pane picks it up from `/config.json`, which serves it only while the
agent accepts it. If the agent stops or restarts, the pane says so above the composer and keeps your thread; select
**Retry** once it's running again.

## The pane: Threads, Agents and Library

Three tabs sit at the bottom of the pane. Switching keeps what each holds: the thread, the draft in the composer
and a Library search.

- **Threads** is the conversation. Ask a question, or type `@` (or select **+**) to pick an agent or a Library
  document. A picked agent fills in its starter prompt; picked documents become chips and go with the message as
  its sources (up to 10). Backspace in an empty prompt removes the last chip. **Stop**, or Esc, stops a run.
- **Agents** lists the five Word agents, with search, the filters All, Starred, Word and Outlook, stars and
  Recently used. Select an agent for its details (what it does, what it needs, your runs, its instructions);
  **Run agent** puts it in the composer. Stars, run counts and last-used times stay in the pane's local storage.
- **Library** holds the firm's documents (on the mock, 15 across three matters and the firm). Search it (each
  result's snippet shows the matching words in bold), narrow it with one of **This matter**, **Precedents**,
  **Playbooks** or **Clause bank**, select a result to preview it, and **Add** it to the composer as a source.

**The matter.** The header's matter button (**Matter: No matter** in a new document) sets the document's matter:
Northwind · Supply MSA, Harbor Lane · Mutual NDA or Contoso · Logistics services. Counsel saves the matter's id,
and nothing else, in the document's settings, so the choice travels with the document. The matter drives the
Library's **This matter** filter and goes with each run.

**Clarifying questions.** An agent can stop to ask you something. A question card rises above the composer, one
question at a time ("1 of 2"): pick an option (↑, ↓ and Enter work too), type an answer where the question allows
one, or **Skip**. Esc in the card skips the question and never stops the run; the close button skips them all. Your
answers stay listed in the run. Counsel never answers for you: a skipped question chooses nothing. An agent that
needs a source you haven't attached asks which Library document to use, offering first the documents that back its
checks, then the others; within each, the matter's documents and the firm's (every matter's when there's no matter),
newest first. Skip that question, or have no document of that kind, and the run ends saying what it needs. Pick a
document that backs none of its checks and it says so rather than that the draft already matches.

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

Fake mode has no document to look at; in the browser console, `__counselFake` shows it (for example
`__counselFake.paragraphText("nw-payment")` or `__counselFake.trackedChanges("nw-payment")`). Its scenarios apply
to agents too: `happy` (the default), `slow` (`&scenario=slow`, to try Stop) and `error` (`&scenario=error`).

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

Only the `mock` provider runs today; GitHub Copilot arrives in M4. The Copilot SDK spike uses the same keys:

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
