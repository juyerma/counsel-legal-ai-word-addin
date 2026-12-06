import { expect, test, type Page } from "@playwright/test";

const QUESTION = "What are the payment terms?";
/**
 * The mock runner is seeded by the prompt. This one streams its answer in 4 deltas; QUESTION's answer is short
 * enough to arrive in 2.
 */
const LONG_ANSWER_QUESTION = "Summarize the confidentiality obligations.";

type FakeWindow = Window & { __counselFake?: { lastSelected: { pid: string; quote: string } | null } };

async function openPane(page: Page, query = ""): Promise<void> {
  await page.goto(`/word.html?fake=1${query}`);
}

function promptBox(page: Page) {
  return page.getByRole("textbox", { name: "Ask Counsel anything" });
}

async function ask(page: Page): Promise<void> {
  await promptBox(page).fill(QUESTION);
  await promptBox(page).press("Enter");
}

function answerReady(page: Page) {
  return page.getByRole("status").filter({ hasText: "Answer ready" });
}

function doneSteps(page: Page) {
  return page.getByTestId("steps").locator('li[data-status="done"]');
}

function citationChips(page: Page) {
  return page.locator("button[data-pid]");
}

/** Runs in the page: the answer's length every `intervalMs`, until the live region announces `ready`. */
function sampleAnswerLengths(opts: { intervalMs: number; timeoutMs: number; ready: string }): Promise<number[]> {
  return new Promise((resolve) => {
    const lengths: number[] = [];
    const deadline = Date.now() + opts.timeoutMs;
    const timer = setInterval(() => {
      lengths.push(document.querySelector('[data-testid="answer"]')?.textContent?.length ?? 0);
      const announced = Array.from(document.querySelectorAll('[role="status"]')).some(
        (el) => el.textContent === opts.ready,
      );
      if (announced || Date.now() > deadline) {
        clearInterval(timer);
        resolve(lengths);
      }
    }, opts.intervalMs);
  });
}

test("ask answers from the whole document and shows citations", async ({ page }) => {
  await openPane(page);
  await ask(page);

  await expect(answerReady(page)).toBeVisible();
  await expect.poll(() => doneSteps(page).count()).toBeGreaterThanOrEqual(2);
  await expect.poll(() => citationChips(page).count()).toBeGreaterThanOrEqual(2);
  await expect(page.getByTestId("answer")).toHaveText(/^Based on the clauses I read/);
});

test("answer grows incrementally", async ({ page }) => {
  await openPane(page);
  await promptBox(page).fill(LONG_ANSWER_QUESTION);

  const sampling = page.evaluate(sampleAnswerLengths, { intervalMs: 30, timeoutMs: 20_000, ready: "Answer ready" });
  await promptBox(page).press("Enter");
  const lengths = await sampling;

  await expect(answerReady(page)).toBeVisible();
  expect(new Set(lengths.filter((n) => n > 0)).size).toBeGreaterThanOrEqual(3);
});

test("citation click selects in the fake", async ({ page }) => {
  await openPane(page);
  await ask(page);
  await expect(answerReady(page)).toBeVisible();

  const chip = citationChips(page).first();
  const pid = await chip.getAttribute("data-pid");
  expect(pid).toBeTruthy();
  await chip.click();

  await expect
    .poll(() => page.evaluate(() => (window as FakeWindow).__counselFake?.lastSelected?.pid ?? null))
    .toBe(pid);
});

test("error scenario shows error with reference", async ({ page }) => {
  await openPane(page, "&scenario=error");
  await ask(page);

  await expect(page.getByText("Counsel couldn't finish. Your document wasn't changed.")).toBeVisible();
  await expect(page.getByText(/^Reference: \S+$/)).toBeVisible();
  await expect(answerReady(page)).toHaveCount(0);
});

test("stop cancels", async ({ page }) => {
  await openPane(page, "&scenario=slow");
  await ask(page);

  await page.getByRole("button", { name: "Stop" }).click();

  await expect(page.getByTestId("run").getByText("Stopped.")).toBeVisible();
  await expect(page.getByRole("button", { name: "Stop" })).toBeHidden();
});
