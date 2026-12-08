# Counsel

**An AI legal assistant for Microsoft Word.** Agents review the open contract against the firm's playbooks, clause
bank and term sheets, ask the lawyer what they need to know, and propose edits that land in the document as tracked
changes, only when the lawyer clicks Apply.

[![CI](https://github.com/juyerma/counsel-legal-ai-word-addin/actions/workflows/ci.yml/badge.svg)](https://github.com/juyerma/counsel-legal-ai-word-addin/actions/workflows/ci.yml)
[![License: MIT](https://img.shields.io/badge/license-MIT-blue.svg)](LICENSE)
![TypeScript](https://img.shields.io/badge/TypeScript-6.0-3178C6?logo=typescript&logoColor=white)
![Office.js](https://img.shields.io/badge/Office.js-Word_add--in-2B579A)
![React](https://img.shields.io/badge/React-18-61DAFB?logo=react&logoColor=black)

> **Status.** Milestones M0–M3 are built: 959 unit tests and 26 end-to-end tests pass, and the core flows have
> been checked by hand in Word for Mac 16.120 and Word on the web. The model today is a **deterministic mock runner**:
> scripted agents that read the real document, so everything is demoable without API keys. **Next is M4**,
> GitHub Copilot as the real model runner; its security gate passed on 2026-12-08, and the runner itself isn't
> built yet. See [Roadmap](#roadmap).

![Counsel's task pane in Word for Mac, next to a master supply agreement. Document Review has run: the pane lists its steps and answer, and a suggestion to define "Parties" with a redline preview and Apply, Apply with comment and Reject this run buttons. In the document, the words the suggestions target are highlighted.](docs/images/hero-document-review.png)

<sub>Document Review in Word for Mac (dark theme) on the sample supply agreement. Counsel highlights what each
suggestion targets; nothing in the document changes until the lawyer applies it.</sub>

## Why

Contract work happens in Word, and lawyers redline in tracked changes. An assistant that lives in a side panel and
pastes rewritten text back into the document breaks both habits: the lawyer can't see what changed, can't reject it
the usual way, and may lose their own edits.

Counsel works the way a careful associate would. It reads the whole document, checks it against the sources the
lawyer picks (a term sheet, a playbook, the firm's clause bank), asks when something is ambiguous rather than
guessing, and drafts each change as a small, reviewable suggestion. Applying one writes a tracked change under the
lawyer's name; **Reject this run** takes back what Counsel wrote and never touches what the lawyer wrote.

## Features

- **Agents for common legal tasks**, picked with `@` in a chat thread: Term Sheet Conformer, Document Review,
  Clause Benchmarking, NDA Review and Key Terms Summary.
- **Clarifying questions.** An agent can pause to ask which source to use or which side the firm acts for, and
  follows the answer. A skipped question chooses nothing.
- **Suggestions you review first:** word-level redline previews of edits, flags that become Word comments, and
  whole paragraphs to insert or delete, with a risk level, tags for changed amounts, dates and deletions, and the
  source text a suggestion rests on.
- **Applied as tracked changes.** Apply, Apply all, Apply with comment, Show (selects the text in Word), Copy,
  and Discard, with Undo. If the lawyer edited the paragraph since Counsel read it, the edit is rebased around theirs or
  shown as a conflict.
- **Reject this run** undoes Counsel's own tracked changes and comments from one run, and leaves the lawyer's and
  co-authors' changes alone.
- **A Library of firm documents** (precedents, playbooks, clause banks, term sheets, emails and notes) with search,
  filters and matters. The document's matter is saved in the document itself.
- **Saved threads and History.** Every thread is saved locally and reopens later with its suggestions still
  actionable, even after Word gives the paragraphs new ids.
- **Citations.** Key Terms Summary cites each term; a citation chip selects its paragraph in Word.

## Feature tour

### Agents

| Agent | What it does | Needs |
|---|---|---|
| **Term Sheet Conformer** | Conforms the draft to the agreed term sheet: payment terms, liability cap, renewal | A term sheet (asks which one) |
| **Document Review** | Reads the draft on its own terms: undefined or inconsistent terms, missing clauses it then drafts | Nothing |
| **Clause Benchmarking** | Compares key clauses with the firm's clause bank, for the side the firm acts for | A clause bank; asks which side |
| **NDA Review** | Reviews a mutual NDA against the firm's NDA playbook | An NDA playbook |
| **Key Terms Summary** | Lists the key commercial terms, each cited to its paragraph; changes nothing | Nothing |

Each agent is a YAML definition (what it does, what it needs, its instructions) in
[`packages/agent/agents/`](packages/agent/agents).

<table>
  <tr>
    <td width="33%" valign="top">
      <img src="docs/images/agents-tab.png" alt="The Agents tab: a search box, All, Starred, Word and Outlook filters, a Recently used list and all five agents with their one-line descriptions. Document Review is starred.">
      <br><sub><b>Agents.</b> Search, filters, stars and recently used. Each agent has a details page with its
      instructions and the threads it ran in.</sub>
    </td>
    <td width="33%" valign="top">
      <img src="docs/images/clarifying-question.png" alt="Clause Benchmarking is running and asking 2 clarifying questions. A question card above the composer reads 1 of 2, Which clause bank should I use?, with the options Clause bank (2026) and Clause bank (2022, superseded), and a Skip button.">
      <br><sub><b>Clarifying questions.</b> Clause Benchmarking asks which clause bank to use, then which side the
      firm acts for. Keyboard works: ↑, ↓, Enter, Esc to skip.</sub>
    </td>
    <td width="33%" valign="top">
      <img src="docs/images/suggestions-redline-preview.png" alt="A finished Clause Benchmarking run: its steps (asking 2 clarifying questions, using Clause bank 2026, read the whole document, 32 paragraphs, compared with the clause bank), the two answers given, a short answer, and a card of 3 suggestions with Apply all. The first, Cap liability at 12 months' fees, previews six (6) struck through and twelve (12) inserted.">
      <br><sub><b>Steps, answer and suggestions.</b> Each edit is previewed as a word-level redline against the
      paragraph Counsel read.</sub>
    </td>
  </tr>
</table>

### Applying suggestions as tracked changes

![The document after Apply all, with Word's All Markup view: in 9.1 "six (6)" is replaced by "twelve (12)" as tracked changes, a carve-out is inserted at the end of 9.2, and the late-payment clause 5.3 is a tracked deletion shown in the margin. In the pane, the card reads 3 applied, 0 discarded, with Show on each row and a Reject this run button.](docs/images/apply-tracked-changes.png)

<sub>Clause Benchmarking's three suggestions after **Apply all**: an edit in 9.1, a carve-out added to 9.2 and the
late-payment clause deleted, all as ordinary Word tracked changes the lawyer can accept or reject. **Reject this
run** takes back exactly these. (Author names in the margin are blanked out.)</sub>

<table>
  <tr>
    <td width="33%" valign="top">
      <img src="docs/images/paragraph-deletion-suggestion.png" alt="Suggestion rows: Carve confidentiality and indemnity out of the exclusion, previewing an inserted phrase, and Remove late-payment interest, tagged Deletes text, previewing the whole paragraph struck through. Each row has a bin, Apply with comment and Apply.">
      <br><sub><b>Paragraph suggestions.</b> Agents can delete a paragraph or draft a new one; a new paragraph
      takes its anchor's style and numbering (after 4.2 it becomes 4.3).</sub>
    </td>
    <td width="33%" valign="top">
      <img src="docs/images/library-tab.png" alt="The Library tab: a search box, the filters This matter, Precedents, Playbooks and Clause bank, and results such as Contoso MSA 2025 (signed).pdf, RE Fairway pricing.msg, Supply MSA playbook (buy-side).docx and Term Sheet v2 and v3, each with its matter, type, a snippet and an Add button.">
      <br><sub><b>Library.</b> The firm's documents across matters, with search and snippets. <b>Add</b> attaches
      one to the next message as a source.</sub>
    </td>
    <td width="33%" valign="top">
      <img src="docs/images/history.png" alt="History: under This document, two Clause Benchmarking threads and a Document Review thread, each with its run count, when it last changed and a delete button.">
      <br><sub><b>History.</b> This document's threads first, then recent ones from other documents. A reopened
      thread can still apply, show and reject its suggestions.</sub>
    </td>
  </tr>
</table>

The screenshots show Word for Mac running the mock runner on copies of the sample supply agreement. The pane
follows Word's light or dark theme.

## Architecture

An npm-workspaces monorepo in strict TypeScript. The task pane runs inside Word; the agent service runs on the
lawyer's machine, on loopback only, and the pane reaches it through its own HTTPS origin.

```mermaid
flowchart LR
  subgraph Word["Microsoft Word · Mac or web"]
    Doc[("Document")]
    subgraph Pane["Task pane · React 18 · Fluent UI v9"]
      UI["Threads · Agents<br/>Library · History"]
      GW["office-gateway<br/>snapshot · edit engine<br/>Reject this run"]
    end
  end
  subgraph Service["Agent service · Fastify · 127.0.0.1:4000"]
    API["HTTP API<br/>runs · agents · library · threads"]
    Store[("Thread store<br/>.counsel/threads")]
    Reg{"Runner<br/>registry"}
    Mock["MockRunner<br/>deterministic · today"]
    Cop["GitHub Copilot runner<br/>M4 · next"]
  end
  UI --- GW
  GW <-->|"Office.js"| Doc
  UI <-->|"/api proxy · JSON + SSE"| API
  API --> Store
  API --> Reg
  Reg --> Mock
  Reg -.-> Cop
```

| Package | Responsibility |
|---|---|
| [`packages/shared`](packages/shared) | The contracts, as zod schemas both sides parse: runs, snapshots, events, suggestions, questions, threads, Library. The SSE encoder and incremental parser. Text operations: quote compilation, word diff, rebase and re-anchoring. |
| [`packages/agent`](packages/agent) | The local service: runs with a resumable SSE event stream, clarifying-question round trips, the agent catalog, the Library with full-text search, the thread store, and the runner seam with the deterministic `MockRunner`. |
| [`packages/office-gateway`](packages/office-gateway) | Everything that touches Word: capability detection, the document snapshot, highlights, the edit engine (rebase, conflicts, tracked changes, read-back verification), Reject this run, re-finding paragraphs by text, a single-writer queue, and `FakeWordDocument`, the fake host behind fake mode. |
| [`packages/taskpane`](packages/taskpane) | The React 18 pane: Fluent UI v9 restyled to an editorial monochrome theme, zustand stores, `motion` animations (instant under reduced motion), and the Word manifest. Vite serves it over HTTPS and proxies `/api` to the service. |
| [`packages/e2e`](packages/e2e) | Playwright tests that drive the real pane and service in Chromium against the fake Word host. |

### The edit pipeline

The core problem is writing into a legal document that the lawyer may be editing at the same moment, without ever
overwriting their words. Every suggestion takes the same path, from snapshot to Reject this run:

```mermaid
sequenceDiagram
  actor Lawyer
  participant Pane as Task pane
  participant Word
  participant Service as Agent service
  participant Runner
  Lawyer->>Pane: Send, with an agent and sources
  Pane->>Word: Read every paragraph (snapshot)
  Pane->>Service: POST /v1/runs with the snapshot
  Service->>Runner: Run the agent
  Runner-->>Service: Quote the text to change, and its replacement
  Service->>Service: Compile the quote to word-level ops and validate
  Service-->>Pane: Suggestion (SSE)
  Pane->>Word: Highlight its target, write nothing yet
  Lawyer->>Pane: Apply
  Pane->>Word: Re-read the live paragraph
  Note over Pane,Word: Unchanged: write. Edited elsewhere: rebase. Overlap: conflict.
  Pane->>Word: Track changes on, write, restore the lawyer's mode (one Word.run)
  Pane->>Word: Read back, verify, fingerprint Counsel's changes
  Pane->>Service: Save the status and what was written
  Lawyer->>Pane: Reject this run
  Pane->>Word: Reject only the fingerprinted changes
```

The safety properties that follow from it:

- **Never writes over the lawyer's text.** An edit is rebased only when the lawyer's change lies clear of it.
  Otherwise it's a conflict: the row offers Copy, and **Apply to current text**, which moves the edit onto the new
  text only if it finds the target words there exactly once.
- **Conflicts instead of guesses.** A quote that matches twice must say which occurrence; a paragraph that can't be
  told apart from another, or found at all, is a conflict, and nothing is written.
- **Reject touches only Counsel's changes.** Counsel records the tracked changes each Apply created. Reject this run
  rejects those and only those, keeps any comment the lawyer replied to, and leaves a change alone (and says so) if
  it can no longer tell it apart from someone else's.
- **Re-find by text.** Word may give paragraphs new ids when a document reopens (Microsoft documents them as
  session-scoped). Apply, Show, highlights, citations and Reject this run then find each paragraph by its exact
  text, nearest its old position, and treat ambiguity as a conflict.
- **Nothing is written without a click.** There is no auto-apply mode. Locked content controls are detected and
  refused.

## Engineering highlights

- **Contracts first.** Requests, responses, SSE events and saved threads are zod schemas in `packages/shared`: the
  service parses what it receives and stores, and the pane parses what comes back. Suggestions are validated when
  built (ops sorted and inside the text, the quote present, a cited source quote really in the source) and the
  service drops any that fail.
- **Two fakes of Word, and real tests on them.** A hand-rolled fake of the Office.js proxy surface keeps Word's
  batching rules (queued loads, `PropertyNotLoaded`, live ranges, tracked changes, paging) and models Word for Mac's
  differences, so the real Office.js edit engine is unit-tested. `FakeWordDocument` stands in for the whole document
  in fake mode, with tracked changes, comments, settings and a `renumber()` that changes every id like a reopen:
  the full app runs in a browser, and 26 Playwright tests drive it end to end.
- **Probed real Word before building on it.** An Office.js probe add-in ([`probe/`](probe)) ran about 35 checks in
  Word and Outlook on the web and on Mac. It found, among others, that on Mac `insertParagraph("After")` hands the
  anchor's id to the new paragraph, that Word's search placed 11 of 11 test edits on Mac but 8 of 11 on the web,
  and that on the web rejecting a tracked change doesn't always restore the text. The edit engine inserts before
  the following paragraph, reads every write back, and reports an incomplete undo instead of hiding it.
- **Hand checks in real Word, and fixes.** The scripted check in Word for Mac 16.120 found that `getText` ends a
  paragraph with its paragraph mark, that `detachFromList` throws on a new paragraph and setting a style after
  joining a list takes it out again, and that a deleted paragraph's own tracked changes can omit its deletion. Each is
  fixed, modelled in the fake and tested, and passed a re-check on Mac; Word on the web passed.
- **Local, private by default.** The service listens on `127.0.0.1` only and checks a per-start 32-byte dev token
  (a `0600` file, compared in constant time) on every request; the pane gets it from its own origin, with CORS off.
  Threads are saved on the machine as JSON; document snapshots are never stored, only the paragraphs suggestions
  target.
- **No document text in logs.** Run logs carry ids, counts and codes only, error responses never echo a request
  body, and Library search logs drop the query. Tests assert that clause text and prompts don't reach the logs.
- **Locked-down model runtime.** M4's gate is a spike that runs the GitHub Copilot SDK with a GitHub token under
  lockdown: the session may offer only Counsel's two tools, a permission handler approves nothing else, and none of
  the run's data may land outside a temporary root. It passed on 2026-12-08.
- **Decisions on the record.** 24 architecture decision records, a tradeoffs index giving what each choice costs if
  it's wrong, and a progress log with test counts and the manual-check scripts. Lint forbids `eval`, `new Function`,
  `innerHTML` and `dangerouslySetInnerHTML`.
- **How it was built.** Design first, then a written plan per milestone, implemented with AI coding agents (Claude
  Opus 5.5): every task test-driven and code-reviewed before the next one started, a whole-branch review before
  each merge, and the checks in real Word run by hand.

## Getting started

**Prerequisites:** Node.js 22.13 or later (CI runs Node 24) and npm. For Word: Word for Mac, or Word on the web.

```sh
git clone https://github.com/juyerma/counsel-legal-ai-word-addin.git
cd counsel-legal-ai-word-addin
npm install
```

### In a browser, without Word or keys

```sh
npm run dev:fake
```

Open <https://localhost:3000/word.html?fake=1> and accept the self-signed certificate. Fake mode replaces Word
with an in-memory copy of the sample supply agreement (add `&doc=nda` for the sample NDA, `&fresh=1` to start from a
clean copy). Type `@conform`, press Enter twice, pick **Term Sheet v3**, then **Apply all**. The browser console's
`__counselFake` shows the document, for example `__counselFake.trackedChanges("nw-payment")`.

### In Word for Mac

```sh
npx office-addin-dev-certs install   # once: trusts the Office dev certificate (asks for your password)
npm run fixtures:docx                # writes the sample .docx files to test-docs/
npm run dev
npx office-addin-debugging start packages/taskpane/manifests/word.xml desktop --app word
```

Open `test-docs/northwind-supply-msa.docx` and choose **Home → Counsel**.

### In Word on the web

Run `npm run dev`, open a document in Word on the web, choose **Home → Add-ins → Advanced… → Upload My Add-in** and
pick `packages/taskpane/manifests/word.xml`. Counsel then sits under **Home → More Options (…)**.

### Tests

```sh
npm test                           # Vitest: 959 tests in 59 files
npm run typecheck                  # tsc -b
npm run lint                       # ESLint, type-checked rules
npx playwright install chromium    # once
CI=1 npm run e2e                   # Playwright: 26 tests; needs ports 3000 and 4000 free
```

The [development guide](docs/development.md) covers each agent's demo script, certificate troubleshooting, saved
threads, the mock's `slow` and `error` scenarios, and keys.

## Project structure

```text
.
├── packages/
│   ├── shared/           contracts (zod), SSE, text ops: compile, diff, rebase, re-anchor
│   ├── agent/            Fastify service, MockRunner, thread store
│   │   ├── agents/       the five agent definitions (YAML)
│   │   ├── library/      15 sample documents: 3 matters, plus firm-wide
│   │   └── spikes/       Copilot SDK lockdown spike (M4's gate)
│   ├── office-gateway/   Office.js snapshot, edit engine, Reject this run, FakeWordDocument
│   ├── taskpane/         React pane, Vite config, Word manifest
│   └── e2e/              Playwright tests on the fake host
├── probe/                Office.js platform probe (M0, throwaway)
├── scripts/              sample .docx generator
└── docs/                 decisions, tradeoffs, progress, development guide, screenshots
```

## Roadmap

| Milestone | Scope | Status |
|---|---|---|
| M0 | Office.js platform probe on Word and Outlook (web, Mac); Copilot SDK spike | Done |
| M1 | Monorepo, contracts, gateway, agent service, a mock Ask run with citations | Done |
| M2 | The complete Word thread: suggestions, tracked changes, rebase and conflicts, Reject this run | Done |
| M3 | Agents, Library and matters, clarifying questions, paragraph inserts and deletes, saved threads and History | Done; core flows checked by hand in Word for Mac 16.120 and Word on the web |
| M4 | GitHub Copilot as the model runner | Next: gate passed 2026-12-08, runner not built |
| M5 | Outlook: a legal brief of received mail, suggested changes in drafts | Not started |
| M6 | Hardening and release | Not started |

## Documentation

- [Development guide](docs/development.md)
- [Platform probe](probe/README.md): the Office.js checks run in real Word and Outlook before building

## License

[MIT](LICENSE) © 2026 Julien Yerma

## Disclaimer

Counsel is an independent project. It is not affiliated with, or endorsed by, Harvey, Legora or Microsoft; product
names are trademarks of their owners. The sample documents, matters, companies and people in this repository are
fictional. Counsel is a prototype and does not give legal advice.
