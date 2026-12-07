import { expect, test, type Page } from "@playwright/test";
import { conform, documentState, fake, openPane, rejectThisRun, row } from "./helpers";

/** The Northwind MSA's payment and liability clauses (`nw-payment`, `nw-liability`) as the fixture has them. */
const PAYMENT = "Customer shall pay each invoice within thirty (30) days of receipt.";
const LIABILITY =
  "Except for breaches of confidentiality, each Party’s total liability under this Agreement shall not exceed " +
  "the fees paid in the six (6) months preceding the claim.";

/** The mock Term Sheet Conformer's suggestions on the Northwind MSA, by their titles. */
const TITLES = {
  payment: "Payment terms to Net 45",
  renewal: "Renewal isn't in the term sheet",
  liability: "Cap liability at 12 months' fees",
} as const;

async function runConformer(page: Page): Promise<void> {
  await openPane(page);
  await conform(page);
}

/**
 * Runs in the page: the computed opacity of each element matching `selector` when it is first inserted, on its own or
 * inside a larger subtree (a card with its rows), until `count` have appeared or `timeoutMs` passes.
 */
function recordOpacityOnInsert(opts: { selector: string; count: number; timeoutMs: number }): Promise<string[]> {
  return new Promise((resolve) => {
    const seen = new Set<Element>();
    const opacities: string[] = [];
    const record = (el: Element) => {
      if (seen.has(el)) return;
      seen.add(el);
      opacities.push(getComputedStyle(el).opacity);
    };
    const observer = new MutationObserver((mutations) => {
      for (const mutation of mutations) {
        for (const node of mutation.addedNodes) {
          if (!(node instanceof Element)) continue;
          if (node.matches(opts.selector)) record(node);
          node.querySelectorAll(opts.selector).forEach(record);
        }
      }
      if (opacities.length >= opts.count) done();
    });
    const timer = setTimeout(() => done(), opts.timeoutMs);
    function done() {
      observer.disconnect();
      clearTimeout(timer);
      resolve(opacities);
    }
    observer.observe(document.body, { childList: true, subtree: true });
  });
}

test("apply all writes tracked changes and a comment", async ({ page }) => {
  await runConformer(page);
  await page.getByRole("button", { name: "Apply all (3)" }).click();

  await expect(page.locator('[data-testid="suggestion"][data-status="applied"]')).toHaveCount(3);
  expect(await fake(page, (f) => f.paragraphText("nw-payment"))).toBe(
    "Customer shall pay each invoice within forty-five (45) days of receipt.",
  );
  expect(await fake(page, (f) => f.trackedChanges("nw-payment"))).toContainEqual({ type: "Added", text: "forty-five" });
  expect(await fake(page, (f) => f.comments("nw-renewal"))).toHaveLength(1);
  // The flag's comment counts as applied.
  await expect(page.getByText("3 applied · 0 discarded")).toBeVisible();
});

test("a run and discard leave the document as it was; undo changes the Apply all count back", async ({ page }) => {
  await openPane(page);
  const before = await documentState(page);
  expect(before).toMatchObject({ trackedChanges: 0, comments: 0 });

  await conform(page);
  // Apply all is enabled once the run has completed.
  await expect(page.getByRole("button", { name: "Apply all (3)" })).toBeEnabled();
  expect(await documentState(page)).toEqual(before);

  await page.getByRole("button", { name: "Discard" }).first().click();
  await expect(page.getByRole("button", { name: "Apply all (2)" })).toBeVisible();
  expect(await documentState(page)).toEqual(before);

  await page.getByRole("button", { name: "Undo" }).click();
  await expect(page.getByRole("button", { name: "Apply all (3)" })).toBeVisible();
  expect(await documentState(page)).toEqual(before);
});

test("a lawyer edit elsewhere is rebased; an overlapping one is a conflict", async ({ page }) => {
  await runConformer(page);
  const lawyersPayment = "Customer shall pay each invoice within thirty (30) days of receipt of a valid invoice.";
  const lawyersLiability = LIABILITY.replace("six (6)", "nine (9)");
  await fake(page, (f, text) => f.replaceText("nw-payment", text), lawyersPayment);
  await fake(page, (f, text) => f.replaceText("nw-liability", text), lawyersLiability);
  const lawyersChanges = await fake(page, (f) => f.trackedChanges("nw-liability"));

  await page.getByRole("button", { name: "Apply all (3)" }).click();

  await expect(row(page, TITLES.payment)).toHaveAttribute("data-status", "applied");
  expect(await fake(page, (f) => f.paragraphText("nw-payment"))).toContain(
    "forty-five (45) days of receipt of a valid invoice",
  );
  await expect(row(page, TITLES.liability)).toHaveAttribute("data-status", "conflict");
  await expect(row(page, TITLES.liability).getByRole("button", { name: "Apply to current text" })).toBeVisible();
  // Counsel wrote nothing on the conflicting paragraph: it is exactly as the lawyer left it.
  expect(await fake(page, (f) => f.paragraphText("nw-liability"))).toBe(lawyersLiability);
  expect(await fake(page, (f) => f.trackedChanges("nw-liability"))).toEqual(lawyersChanges);
  expect(await fake(page, (f) => f.comments("nw-liability"))).toEqual([]);
});

test("reject this run undoes Counsel's changes and keeps the lawyer's edit in the same paragraph", async ({ page }) => {
  await runConformer(page);
  await page.getByRole("button", { name: "Apply all (3)" }).click();
  await expect(page.locator('[data-testid="suggestion"][data-status="applied"]')).toHaveCount(3);
  expect(await fake(page, (f) => f.comments("nw-renewal"))).toHaveLength(1);
  // The lawyer adds a word to the paragraph Counsel changed, away from Counsel's change.
  const lawyersPayment = "Customer shall pay each undisputed invoice within forty-five (45) days of receipt.";
  await fake(page, (f, text) => f.replaceText("nw-payment", text), lawyersPayment);

  await rejectThisRun(page);

  // Counsel's change undone around the lawyer's word, which stays.
  await expect(page.locator('[data-testid="suggestion"][data-status="rejected"]')).toHaveCount(3);
  expect(await fake(page, (f) => f.paragraphText("nw-payment"))).toBe(
    PAYMENT.replace("each invoice", "each undisputed invoice"),
  );
  expect(await fake(page, (f) => f.trackedChanges("nw-payment"))).toEqual([]);
  expect(await fake(page, (f) => f.comments("nw-renewal"))).toEqual([]);
  expect(await fake(page, (f) => f.paragraphText("nw-liability"))).toBe(LIABILITY);
  expect(await fake(page, (f) => f.trackedChanges("nw-liability"))).toEqual([]);
  await expect(page.getByText(/left the changes of/)).toHaveCount(0);
});

test("reduced motion shows suggestions without animation", async ({ page }) => {
  await page.emulateMedia({ reducedMotion: "reduce" });
  await openPane(page);
  const firstOpacities = page.evaluate(recordOpacityOnInsert, {
    selector: '[data-testid="suggestion"]',
    count: 3,
    timeoutMs: 20_000,
  });

  await conform(page);

  expect(await firstOpacities).toEqual(["1", "1", "1"]);
  await expect(page.locator('[data-reduced-motion="true"]')).toHaveCount(1);
});
