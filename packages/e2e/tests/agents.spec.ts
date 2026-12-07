import { expect, test, type Page } from "@playwright/test";
import { addFromLibrary, documentState, fake, openPane, openTab, pickFromComposer, promptBox, row } from "./helpers";

/** The question Clause Benchmarking asks without a clause bank attached, and the one it always asks. */
const CLAUSE_BANK_QUESTION = "Which clause bank should I use?";
const SIDE_QUESTION = "Which side does the firm act for?";

/** Picks `agent` from the composer's @ picker (filtered by `filter`) and sends its starter prompt. */
async function runAgent(page: Page, filter: string, agent: string): Promise<void> {
  await pickFromComposer(page, filter, agent);
  await expect(page.getByRole("button", { name: `Remove ${agent}` })).toBeVisible();
  await promptBox(page).press("Enter");
}

function questionCard(page: Page) {
  return page.getByTestId("question-card");
}

/** The run completed without asking the lawyer anything. */
async function expectCompletedWithoutQuestions(page: Page): Promise<void> {
  await expect(page.getByTestId("run")).toHaveAttribute("data-status", "completed");
  await expect(questionCard(page)).toHaveCount(0);
  await expect(page.getByTestId("answered-questions")).toHaveCount(0);
}

test("NDA Review applies the playbook to the NDA", async ({ page }) => {
  await openPane(page, "nda");
  const before = await documentState(page);
  await addFromLibrary(page, "nda playbook", "Mutual NDA playbook.docx");
  await openTab(page, "Threads");
  await expect(page.getByRole("button", { name: "Remove Mutual NDA playbook.docx" })).toBeVisible();

  // "@nda" also lists NDA documents.
  await runAgent(page, "nda", "NDA Review");

  await expect(page.getByTestId("suggestion")).toHaveText([
    /Survival to five years/,
    /Termination notice to 30 days/,
    /New York law is the fallback position/,
  ]);
  await expectCompletedWithoutQuestions(page);

  await page.getByRole("button", { name: "Apply all (3)" }).click();

  await expect(page.locator('[data-testid="suggestion"][data-status="applied"]')).toHaveCount(3);
  expect(await fake(page, (f) => f.paragraphText("nda-16"))).toContain("five (5)");
  expect(await fake(page, (f) => f.paragraphText("nda-15"))).toContain("thirty (30)");
  expect(await fake(page, (f) => f.trackedChanges("nda-16"))).toContainEqual({ type: "Added", text: "five" });
  expect(await fake(page, (f) => f.trackedChanges("nda-15"))).toContainEqual({ type: "Added", text: "thirty" });
  expect(await fake(page, (f) => f.comments("nda-26"))).toHaveLength(1);
  // Nothing else in the NDA changed.
  const after = await documentState(page);
  const changed = after.texts.filter(([pid, text]) => before.texts.find(([p]) => p === pid)?.[1] !== text);
  expect(changed.map(([pid]) => pid).sort()).toEqual(["nda-15", "nda-16"]);
  expect(after.comments).toBe(1);
});

test("Document Review defines Parties, flags a gap and drafts a notices clause", async ({ page }) => {
  await openPane(page);
  await runAgent(page, "document", "Document Review");

  await expect(page.getByTestId("suggestion")).toHaveText([
    /Define “Parties”/,
    /“Confidential information” isn't defined/,
    /Add a notices clause/,
  ]);
  await expectCompletedWithoutQuestions(page);

  const parties = row(page, "Define “Parties”");
  await parties.getByRole("button", { name: "Apply", exact: true }).click();

  await expect(parties).toHaveAttribute("data-status", "applied");
  expect(await fake(page, (f) => f.paragraphText("nw-02"))).toMatch(
    /are each a “Party” and together the “Parties”\.$/,
  );
});

test("Clause Benchmarking asks two questions and follows the answers", async ({ page }) => {
  await openPane(page);
  await runAgent(page, "clause", "Clause Benchmarking");

  const card = questionCard(page);
  await expect(card).toContainText("1 of 2");
  await expect(card).toContainText(CLAUSE_BANK_QUESTION);
  await card.getByRole("option", { name: "Clause bank (2026)", exact: true }).click();
  await expect(card).toContainText("2 of 2");
  await expect(card).toContainText(SIDE_QUESTION);
  await card.getByRole("option", { name: "The supplier (seller)", exact: true }).click();

  await expect(page.getByTestId("suggestion")).toHaveText([
    /Liability cap matches variant B/,
    /Carve confidentiality and indemnity out of the exclusion/,
    /Add termination for convenience/,
  ]);
  await expect(page.getByTestId("run")).toHaveAttribute("data-status", "completed");
  await expect(card).toHaveCount(0);
  await expect(page.getByTestId("steps").getByRole("listitem")).toContainText([
    "Asking 2 clarifying questions",
    "Using Clause bank 2026.docx",
  ]);
  await expect(page.getByTestId("answered-questions").getByRole("listitem")).toHaveText([
    `${CLAUSE_BANK_QUESTION} · Clause bank (2026)`,
    `${SIDE_QUESTION} · The supplier (seller)`,
  ]);
});

test("skipping the clause bank question ends with what's needed", async ({ page }) => {
  await openPane(page);
  await runAgent(page, "clause", "Clause Benchmarking");

  const card = questionCard(page);
  await expect(card).toContainText("1 of 2");
  // Esc in the question card skips the question; it doesn't stop the run.
  await card.getByRole("listbox", { name: CLAUSE_BANK_QUESTION }).press("Escape");
  await expect(card).toContainText("2 of 2");
  await card.getByRole("option", { name: "The customer (buyer)", exact: true }).click();

  await expect(page.getByTestId("answer")).toHaveText(
    "I need a clause bank to run this agent. Attach one from the Library and run again.",
  );
  await expect(page.getByTestId("run")).toHaveAttribute("data-status", "completed");
  await expect(page.getByTestId("run").getByText("Stopped.")).toHaveCount(0);
  await expect(page.getByTestId("suggestions")).toHaveCount(0);
  await expect(card).toHaveCount(0);
  await expect(page.getByTestId("answered-questions").getByRole("listitem")).toHaveText([
    `${CLAUSE_BANK_QUESTION} · Skipped`,
    `${SIDE_QUESTION} · The customer (buyer)`,
  ]);
});

test("Key Terms Summary cites each term", async ({ page }) => {
  await openPane(page);
  await runAgent(page, "key", "Key Terms Summary");

  await expect(page.getByTestId("run")).toHaveAttribute("data-status", "completed");
  await expect(page.getByTestId("answer")).toContainText("Governing law: the State of New York");
  const chips = page.locator("button[data-pid]");
  await expect(chips).toHaveCount(7);
  await expect(page.getByTestId("suggestions")).toHaveCount(0);

  await chips.last().click();

  await expect.poll(() => fake(page, (f) => f.lastSelected?.pid ?? null)).toBe("nw-29");
});

test("Agents tab: a star survives a reload, and Run agent fills the composer", async ({ page }) => {
  await openPane(page);
  await openTab(page, "Agents");
  const agentRow = page
    .getByRole("listitem")
    .filter({ has: page.getByRole("button", { name: "Clause Benchmarking", exact: true }) });
  // The row's actions show (and take clicks) on hover.
  await agentRow.hover();
  await agentRow.getByRole("button", { name: "Star Clause Benchmarking" }).click();
  await expect(agentRow.getByRole("button", { name: "Unstar Clause Benchmarking" })).toHaveAttribute(
    "aria-pressed",
    "true",
  );

  await page.reload();
  await openTab(page, "Agents");
  await page.getByRole("button", { name: "Starred", exact: true }).click();
  const starred = page.getByRole("list", { name: "Agents", exact: true }).getByRole("listitem");
  await expect(starred).toHaveCount(1);
  await expect(starred.getByRole("button", { name: "Unstar Clause Benchmarking" })).toHaveAttribute(
    "aria-pressed",
    "true",
  );

  await starred.getByRole("button", { name: "Clause Benchmarking", exact: true }).click();
  await page.getByRole("button", { name: "Run agent" }).click();

  await expect(page.getByRole("tab", { name: "Threads" })).toHaveAttribute("aria-selected", "true");
  await expect(page.getByRole("button", { name: "Remove Clause Benchmarking" })).toBeVisible();
  await expect(promptBox(page)).toHaveValue(
    "Benchmark this agreement's key clauses against the attached clause bank.",
  );
  await expect(promptBox(page)).toBeFocused();
});
