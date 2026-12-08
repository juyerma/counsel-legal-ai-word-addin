# Counsel probe

A **throwaway developer tool, not product code.** It's a small Office Add-in for Word and Outlook that
runs about 35 automated checks ("probes") against the real Office APIs on Windows, Mac and the web. Each
check records what actually happens, and the results are saved as JSON and combined into one markdown
table. The Counsel add-in's design depends on these answers.

Nothing here is reused in the product. Keep it around so you can rerun it after Office updates.

## One-time setup

```bash
cd probe
npm install
npm run certs        # installs and trusts the Office dev certificate for https://localhost (asks for your password)
```

## Run

```bash
npm run dev          # https://localhost:3100. Serves the add-in and saves results to probe/results/
```

Then sideload it into each client below. In the task pane: **Run all automatic** → do the
**interactive** checks. The pane saves to the server after every run (the status line shows
`Saved results/…`), so closing it loses at most a run in progress; **Save to server** saves again by hand.
An interactive check is skipped if you don't click its **Start** within 90 s, so run each one with its own
**Run** button while you watch. When you have runs from several clients:

```bash
npm run report       # writes probe/results/REPORT.md (matrix of every probe × every client)
```

If **Save to server** fails (for example on another machine), use **Copy JSON** and paste it into
`probe/results/<anything>.json`.

## Sideloading

| Client | How |
|---|---|
| **Word on Mac** | `npm run start:word`. This copies `manifest-word.xml` into `~/Library/Containers/com.microsoft.Word/Data/Documents/wef/` and opens Word. Then **Home → Counsel Probe**. |
| **Word on the web** | Open a new blank document at office.com → **Home → Add-ins → Advanced… → Upload My Add-in** → `manifest-word.xml` (if Home has no Add-ins button, type "Add-ins" in the search box). The probe then sits under **Home → More Options (…) → Counsel Probe**. Or set `WORD_DOC_URL` and run `npm run start:word:web`. |
| **Word on Windows** | The add-in is loaded from `https://localhost:3100`, so the server must run **on the Windows machine**: clone the repo there, `npm install && npm run certs && npm run dev`, then `npm run start:word`. |
| **Outlook (all clients)** | Go to https://aka.ms/olksideload → **My add-ins → Custom Addins → Add a custom add-in → Add from file** → `manifest-outlook.xml`. It then appears in Outlook on the web, new Outlook, classic Outlook on Windows and Outlook on Mac for the same account. The server must be reachable as `https://localhost:3100` from the machine running Outlook. |

## Word: run order (use a NEW BLANK document)

The Word checks insert and delete synthetic test paragraphs (a field, a footnote, a picture, a locked
content control, hidden text, a counterparty redline, a list, a table). In a reused document whose last
paragraph is a list item, setup fails at `startNewList` with `GeneralException`.

1. Click **Run all automatic**. It runs every non-interactive check from top to bottom, starting with
   `word.fixtures.setup`, which types the test paragraphs into the document. The other checks use those
   paragraphs, so they need setup to have run in this document first. If you run a single check with its
   own **Run** button, run `word.fixtures.setup` first.
2. Interactive checks (each one shows its instructions and a **Start** button):
   - `word.events.typing`: click Start, then type in the **TYPE HERE** paragraph for about 5 s.
   - `dialog.roundtrip`: Word on the web may ask you to **Allow** the dialog.
3. Optional, heavy: tick `word.perf.capture` and run it. It generates 3,000 paragraphs, measures capture
   cost, then cleans up. It takes a while on the web.
4. Check that the status line says `Saved results/…` before the next step, which closes the pane.
5. `word.ids.reload`: close and reopen the task pane, then run it. For the
   document-reopen variant, save the document, close and reopen it, then run it again. It compares against
   the id `word.ids.stability` stored in this document, so that check must have run here first.
6. Optional: `word.fixtures.cleanup` removes the test paragraphs.

Also open a **read-only** document (for example, mark a file read-only or open a shared view-only link)
and run `word.document.mode` there.

## Outlook: run order

- **Read mode** (open a received message that has a `.docx` attachment): Run all automatic, then the
  interactive checks `outlook.itemChanged` (pin the pane first) and `outlook.reply.form` (opens a reply
  draft, in a pop-out window on the web; discard it, **nothing is ever sent**). `dialog.roundtrip` needs
  **Allow** on the web.
- **Compose mode** (new message or reply): Run all automatic, then `outlook.compose.selection` (select
  text in the body) and `outlook.compose.insert`.
- Results save to the server after every run; check the status line says `Saved results/…`.

## What the key checks answer

| Probe | Question |
|---|---|
| `word.text.model` | Do Word's `getTextRanges([" "])` tokens match our tokenizer? How do fields, notes, pictures, NBSP, hidden and deleted text show up in `text`, `getText(options)` and `getReviewedText`? |
| `word.offsets.mapping` | Can a backend op `{start, end, insert}` on `baseText` become a minimal tracked change? Strategy A = token arithmetic, B = search, C = `Range.start/end` (WordApiDesktop 1.4). |
| `word.ooxml.revisions` | Do OOXML `w:ins`/`w:del` become real tracked changes, and is the author preserved? |
| `word.tracking.modes` | If we switch to TrackAll, write, and restore the user's mode in the same batch, is the write still tracked? |
| `word.tracking.fingerprintReject` | Can we reject only the changes we made and leave the counterparty's alone? |
| `word.batch.partialFailure` | Does a failed `sync()` partially apply earlier writes? |
| `word.events.*`, `word.ids.*` | Do API writes raise paragraph events, how often do events fire while typing, and how stable are `uniqueLocalId` values? |
| `net.streaming` | Does a streamed `fetch` response arrive incrementally in this webview? |
| `outlook.*` | Concurrency limit, selection shape, reply-form path (1.15 / 1.9 / legacy), ItemChanged when pinned. |

## Privacy

Word checks only record **synthetic** test text. Outlook checks record **only** lengths, counts, types,
file extensions, error codes and timings. They never record message content, subjects, names, addresses
or attachment names.

## Troubleshooting

- **Edge or Chrome reports `ERR_CERT_AUTHORITY_INVALID` for localhost** although `npm run certs` says the
  certificate is installed: the CA can sit in the login keychain without trust settings. Trust it explicitly
  (asks for your password):
  `security add-trusted-cert -r trustRoot -k ~/Library/Keychains/login.keychain-db ~/.office-addin-dev-certs/ca.crt`
- **Outlook on the web shows a blank pane:** the browser's local network access permission blocks
  `outlook.cloud.microsoft` from loading `https://localhost`. Allow local network access for that site when the
  browser asks, or in its site permissions, then reopen the pane. Word on the web was not blocked in our run.
- **Stale add-in on Mac:** in the task pane, open the info (ⓘ) menu → **Clear Web Cache**, then reopen.
- **Inspect the task pane on Mac:**
  `defaults write com.microsoft.Word OfficeWebAddinDeveloperExtras -bool true` (same for
  `com.microsoft.Outlook`), restart the app, then right-click the pane → **Inspect Element** (Safari Web
  Inspector).
- **Headless check without trusted certs:** `PROBE_INSECURE=1 npm run dev` uses a self-signed certificate.
  Fine for `curl -k`; Office desktop apps will refuse it.
- `npm run validate` checks both manifests with Microsoft's online validator.

## Layout

```
manifest-word.xml, manifest-outlook.xml   add-in only (XML) manifests, https://localhost:3100
word.html, outlook.html, dialog.html      pages; office.js from the official CDN
server/probeApi.ts                        Vite middleware: POST/GET /api/results, GET /api/stream
src/core/                                 probe registry, runner, error serialization, UI, results
src/word/                                 fixtures, OOXML helper, offset strategies, probes/
src/outlook/                              Mailbox helpers and probes
src/shared/                               capabilities, web platform, streaming, dialog probes
scripts/report.mjs                        results/*.json → results/REPORT.md
results/sample/                           a fabricated SAMPLE file for testing the report only
```
