import { expect, test, type Page } from "@playwright/test";
import {
  conform,
  documentState,
  fake,
  openHistory,
  openPane,
  openTab,
  openThreadFromHistory,
  rejectThisRun,
  row,
  runAgent,
  type SavedSuggestionStatus,
  waitForSaved,
} from "./helpers";

/** The Northwind MSA's clauses as the fixture has them. */
const PAYMENT = "Customer shall pay each invoice within thirty (30) days of receipt.";
const LATE_PAYMENT =
  "Late payments bear interest at one percent (1%) per month or, if less, the highest rate permitted by law.";

/** The paragraphs the mock agents draft. */
const NOTICES =
  "Notices under this Agreement must be in writing and are effective when delivered to the address a Party " +
  "designates for notices.";
const TERMINATION =
  "Either Party may terminate this Agreement for convenience on ninety (90) days’ written notice to the other Party.";

/** Threads an agent starts are named after it. */
const CONFORMER = "Term Sheet Conformer";
const DOCUMENT_REVIEW = "Document Review";
const CLAUSE_BENCHMARKING = "Clause Benchmarking";

const DOCUMENT_REVIEW_TITLES = [/Define “Parties”/, /“Confidential information” isn't defined/, /Add a notices clause/];

function rowsWithStatus(page: Page, status: SavedSuggestionStatus) {
  return page.locator(`[data-testid="suggestion"][data-status="${status}"]`);
}

/** Runs Clause Benchmarking against the clause bank for the customer, and waits for its 4 suggestions. */
async function benchmarkForCustomer(page: Page): Promise<void> {
  await runAgent(page, "clause", CLAUSE_BENCHMARKING);
  const card = page.getByTestId("question-card");
  await card.getByRole("option", { name: "Clause bank (2026)", exact: true }).click();
  await expect(card).toContainText("2 of 2");
  await card.getByRole("option", { name: "The customer (buyer)", exact: true }).click();

  await expect(page.getByTestId("suggestion")).toHaveText([
    /Cap liability at 12 months' fees \(variant A\)/,
    /Carve confidentiality and indemnity out of the exclusion/,
    /Add termination for convenience/,
    /Remove late-payment interest/,
  ]);
}

/** Every paragraph's text, without its id, and how many tracked changes and comments the document holds. */
async function documentContent(page: Page) {
  const { texts, ...counts } = await documentState(page);
  return { texts: texts.map(([, text]) => text), ...counts };
}

/** The paragraph right after `pid`, if any. */
function paragraphAfter(page: Page, pid: string) {
  return fake(
    page,
    async (f, anchor) => {
      const { paragraphs } = await f.captureSnapshot();
      const at = paragraphs.findIndex((p) => p.pid === anchor);
      const next = at === -1 ? undefined : paragraphs[at + 1];
      return next === undefined ? undefined : { pid: next.pid, text: next.text };
    },
    pid,
  );
}

test("Document Review inserts a notices clause, and Reject this run removes it", async ({ page }) => {
  await openPane(page);
  const before = await documentState(page);
  await runAgent(page, "document", DOCUMENT_REVIEW);
  await expect(page.getByTestId("suggestion")).toHaveText(DOCUMENT_REVIEW_TITLES);

  const notices = row(page, "Add a notices clause");
  await notices.getByRole("button", { name: "Apply", exact: true }).click();

  await expect(notices).toHaveAttribute("data-status", "applied");
  const inserted = await paragraphAfter(page, "nw-30");
  expect(inserted?.text).toBe(NOTICES);
  expect(await fake(page, (f, pid) => f.trackedChanges(pid), inserted?.pid ?? "")).toEqual([
    { type: "Added", text: NOTICES },
  ]);

  await rejectThisRun(page);

  await expect(notices).toHaveAttribute("data-status", "rejected");
  expect((await paragraphAfter(page, "nw-30"))?.pid).toBe("nw-31");
  expect(await documentState(page)).toEqual(before);
});

test("Clause Benchmarking for the customer deletes the late-payment clause and inserts termination", async ({
  page,
}) => {
  await openPane(page);
  const before = await documentState(page);
  await benchmarkForCustomer(page);
  await page.getByRole("button", { name: "Apply all (4)" }).click();

  await expect(rowsWithStatus(page, "applied")).toHaveCount(4);
  expect(await fake(page, (f) => f.paragraphText("nw-18"))).toBe("");
  expect(await fake(page, (f) => f.trackedChanges("nw-18"))).toEqual([{ type: "Deleted", text: LATE_PAYMENT }]);
  const inserted = await paragraphAfter(page, "nw-renewal");
  expect(inserted?.text).toBe(TERMINATION);
  expect(await fake(page, (f, pid) => f.trackedChanges(pid), inserted?.pid ?? "")).toEqual([
    { type: "Added", text: TERMINATION },
  ]);

  await rejectThisRun(page);

  await expect(rowsWithStatus(page, "rejected")).toHaveCount(4);
  expect(await fake(page, (f) => f.paragraphText("nw-18"))).toBe(LATE_PAYMENT);
  expect(await fake(page, (f) => f.trackedChanges("nw-18"))).toEqual([]);
  expect((await paragraphAfter(page, "nw-renewal"))?.pid).toBe("nw-15");
  expect(await documentState(page)).toEqual(before);
});

test("a reopened thread keeps its statuses and can still reject its run", async ({ page }) => {
  await openPane(page);
  await conform(page);
  await page.getByRole("button", { name: "Apply all (3)" }).click();
  await expect(rowsWithStatus(page, "applied")).toHaveCount(3);
  await waitForSaved(page, CONFORMER, ["applied", "applied", "applied"]);

  // The fake document reopens as it was saved.
  await page.reload();
  expect(await fake(page, (f) => f.paragraphText("nw-payment"))).toContain("forty-five (45)");
  await openHistory(page);
  await expect(page.getByRole("list", { name: "This document" }).getByRole("listitem")).toHaveText([
    new RegExp(`^${CONFORMER}`),
  ]);
  await openThreadFromHistory(page, CONFORMER);

  await expect(rowsWithStatus(page, "applied")).toHaveCount(3);
  await rejectThisRun(page);

  await expect(rowsWithStatus(page, "rejected")).toHaveCount(3);
  expect(await fake(page, (f) => f.paragraphText("nw-payment"))).toBe(PAYMENT);
  expect(await fake(page, (f) => f.trackedChanges("nw-payment"))).toEqual([]);
  expect(await fake(page, (f) => f.comments("nw-renewal"))).toEqual([]);
});

test("after the ids change, Apply finds the clause by its text", async ({ page }) => {
  await openPane(page);
  await conform(page);
  await waitForSaved(page, CONFORMER, ["pending", "pending", "pending"]);

  // Reopened with every paragraph's id changed: nw-payment is now nw-payment~r1.
  await fake(page, (f) => f.renumber());
  await page.reload();
  expect(await fake(page, (f) => f.paragraphText("nw-payment~r1"))).toBe(PAYMENT);
  await openHistory(page);
  await openThreadFromHistory(page, CONFORMER);
  const payment = row(page, "Payment terms to Net 45");
  await payment.getByRole("button", { name: "Apply", exact: true }).click();

  await expect(payment).toHaveAttribute("data-status", "applied");
  expect(await fake(page, (f) => f.paragraphText("nw-payment~r1"))).toBe(
    "Customer shall pay each invoice within forty-five (45) days of receipt.",
  );
  expect(await fake(page, (f) => f.trackedChanges("nw-payment~r1"))).toContainEqual({
    type: "Added",
    text: "forty-five",
  });
});

test("after the ids change, Show on a restored pending suggestion selects its clause", async ({ page }) => {
  await openPane(page);
  await conform(page);
  await waitForSaved(page, CONFORMER, ["pending", "pending", "pending"]);

  await fake(page, (f) => f.renumber());
  await page.reload();
  // The lawyer has since written the quote elsewhere too: only the clause's own text tells where it is.
  await fake(page, (f) =>
    f.replaceText("nw-16~r1", `${f.paragraphText("nw-16~r1")} Credits are due within thirty (30) days.`),
  );
  await openHistory(page);
  await openThreadFromHistory(page, CONFORMER);
  const payment = row(page, "Payment terms to Net 45");
  await payment.getByTitle("Show in Word").click();

  await expect
    .poll(() => fake(page, (f) => f.lastSelected))
    .toEqual({ pid: "nw-payment~r1", quote: "thirty (30)" });
  await expect(payment.getByText("Counsel can't find this text in the document now.")).toHaveCount(0);
  await expect(payment.getByText("This text has changed since the answer")).toHaveCount(0);
});

test("after a reopen that changes the ids, Reject this run restores the whole run, the deleted clause too", async ({
  page,
}) => {
  await openPane(page);
  const before = await documentContent(page);
  await benchmarkForCustomer(page);
  await page.getByRole("button", { name: "Apply all (4)" }).click();
  await expect(rowsWithStatus(page, "applied")).toHaveCount(4);
  await waitForSaved(page, CLAUSE_BENCHMARKING, ["applied", "applied", "applied", "applied"]);

  // Reopened with every paragraph's id changed: the deleted late-payment clause is now nw-18~r1, reading "".
  await fake(page, (f) => f.renumber());
  await page.reload();
  expect(await fake(page, (f) => f.paragraphText("nw-18~r1"))).toBe("");
  await openHistory(page);
  await openThreadFromHistory(page, CLAUSE_BENCHMARKING);
  await expect(rowsWithStatus(page, "applied")).toHaveCount(4);
  await rejectThisRun(page);

  await expect(rowsWithStatus(page, "rejected")).toHaveCount(4);
  await expect(page.getByText(/Counsel left the changes of/)).toHaveCount(0);
  expect(await fake(page, (f) => f.paragraphText("nw-18~r1"))).toBe(LATE_PAYMENT);
  expect(await fake(page, (f) => f.trackedChanges("nw-18~r1"))).toEqual([]);
  expect(await documentContent(page)).toEqual(before);
});

test("deleting a thread removes it from History and leaves the document", async ({ page }) => {
  await openPane(page);
  await conform(page);
  await page.getByRole("button", { name: "Apply all (3)" }).click();
  await expect(rowsWithStatus(page, "applied")).toHaveCount(3);
  const applied = await documentState(page);

  await openHistory(page);
  const mine = page.getByRole("list", { name: "This document" });
  await mine.getByRole("button", { name: `Delete ${CONFORMER}`, exact: true }).click();
  const dialog = page.getByRole("dialog", { name: "Delete this thread?" });
  await expect(dialog).toContainText(
    "Changes you applied stay in the document as tracked changes, and Counsel can no longer reject them for you.",
  );
  await dialog.getByRole("button", { name: "Delete", exact: true }).click();

  await expect(dialog).toBeHidden();
  // This document's only thread went, and the section with it.
  await expect(mine).toBeHidden();
  expect(await documentState(page)).toEqual(applied);
  expect(await fake(page, (f) => f.paragraphText("nw-payment"))).toContain("forty-five (45)");

  // Loaded again from the service, it is still gone.
  await page.reload();
  await openHistory(page);
  await expect(page.getByRole("list", { name: "This document" })).toHaveCount(0);
});

test("Agents details Activity lists the agent's thread and opens it", async ({ page }) => {
  await openPane(page);
  await runAgent(page, "document", DOCUMENT_REVIEW);
  await expect(page.getByTestId("suggestion")).toHaveText(DOCUMENT_REVIEW_TITLES);
  const threadId = await waitForSaved(page, DOCUMENT_REVIEW, ["pending", "pending", "pending"]);
  // A new thread, so Activity opens the saved one rather than only showing it.
  await page.getByRole("button", { name: "New thread" }).click();
  await expect(page.getByTestId("run")).toHaveCount(0);

  await openTab(page, "Agents");
  await page
    .getByRole("list", { name: "All agents" })
    .getByRole("button", { name: DOCUMENT_REVIEW, exact: true })
    .click();
  await page.getByRole("tab", { name: "Activity" }).click();
  // Other tests' Document Review threads may be listed too: this one is picked by its id.
  const entry = page.locator(`[data-thread-open="${threadId}"]`);
  await expect(entry).toHaveText(DOCUMENT_REVIEW);
  await entry.click();

  await expect(page.getByRole("tab", { name: "Threads" })).toHaveAttribute("aria-selected", "true");
  await expect(page.getByRole("heading", { name: DOCUMENT_REVIEW, level: 2 })).toBeVisible();
  await expect(page.getByTestId("run")).toHaveAttribute("data-status", "completed");
  await expect(page.getByTestId("suggestion")).toHaveText(DOCUMENT_REVIEW_TITLES);
  await expect(rowsWithStatus(page, "pending")).toHaveCount(3);
});
