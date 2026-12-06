import { expect, test, type JSHandle, type Page } from "@playwright/test";

/** The Northwind MSA's payment and liability clauses (`nw-payment`, `nw-liability`) as the fixture has them. */
const PAYMENT = "Customer shall pay each invoice within thirty (30) days of receipt.";
const LIABILITY =
  "Except for breaches of confidentiality, each Party’s total liability under this Agreement shall not exceed " +
  "the fees paid in the six (6) months preceding the claim.";
const STARTER_PROMPT = "Conform this document to the attached term sheet.";

/** The mock Term Sheet Conformer's suggestions on the Northwind MSA, by their titles. */
const TITLES = {
  payment: "Payment terms to Net 45",
  renewal: "Renewal isn't in the term sheet",
  liability: "Cap liability at 12 months' fees",
} as const;

/** The e2e view of the fake document the pane exposes in fake mode. */
type CounselFake = {
  paragraphText(pid: string): string;
  trackedChanges(pid: string): { type: "Added" | "Deleted"; text: string }[];
  comments(pid: string): { id: string; text: string; replies?: string[] }[];
  replaceText(pid: string, text: string): void;
};
type FakeWindow = Window & { __counselFake?: CounselFake };

/** Runs `fn` in the page on `window.__counselFake`; `text` carries a value from the test, as closures can't. */
async function fake<R>(page: Page, fn: (f: CounselFake, text: string) => R, text = ""): Promise<R> {
  const handle = (await page.waitForFunction(() => (window as FakeWindow).__counselFake)) as JSHandle<CounselFake>;
  try {
    return await handle.evaluate(fn, text);
  } finally {
    await handle.dispose();
  }
}

function row(page: Page, which: keyof typeof TITLES) {
  return page.getByTestId("suggestion").filter({ hasText: TITLES[which] });
}

async function openPane(page: Page): Promise<void> {
  await page.goto("/word.html?fake=1");
}

/** Picks the Term Sheet Conformer from the @ menu, sends its starter prompt and waits for its 3 suggestions. */
async function conform(page: Page): Promise<void> {
  const box = page.getByRole("textbox", { name: "Ask Counsel anything" });
  // Read-only until the agent list loads.
  await expect(box).toBeEditable();
  await box.fill("@term");
  await expect(page.getByRole("listbox", { name: "Agents" })).toBeVisible();
  await box.press("Enter");
  await expect(box).toHaveValue(STARTER_PROMPT);
  await box.press("Enter");
  await expect(page.getByTestId("suggestion")).toHaveCount(3);
}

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

test("discard and undo change the Apply all count", async ({ page }) => {
  await runConformer(page);

  await page.getByRole("button", { name: "Discard" }).first().click();
  await expect(page.getByRole("button", { name: "Apply all (2)" })).toBeVisible();

  await page.getByRole("button", { name: "Undo" }).click();
  await expect(page.getByRole("button", { name: "Apply all (3)" })).toBeVisible();
});

test("a lawyer edit elsewhere is rebased; an overlapping one is a conflict", async ({ page }) => {
  await runConformer(page);
  const lawyersPayment = "Customer shall pay each invoice within thirty (30) days of receipt of a valid invoice.";
  await fake(page, (f, text) => f.replaceText("nw-payment", text), lawyersPayment);
  await fake(page, (f, text) => f.replaceText("nw-liability", text), LIABILITY.replace("six (6)", "nine (9)"));

  await page.getByRole("button", { name: "Apply all (3)" }).click();

  await expect(row(page, "payment")).toHaveAttribute("data-status", "applied");
  expect(await fake(page, (f) => f.paragraphText("nw-payment"))).toContain(
    "forty-five (45) days of receipt of a valid invoice",
  );
  await expect(row(page, "liability")).toHaveAttribute("data-status", "conflict");
  await expect(row(page, "liability").getByRole("button", { name: "Apply to current text" })).toBeVisible();
});

test("reject this run restores Counsel's paragraphs and keeps the lawyer's edit", async ({ page }) => {
  await runConformer(page);
  await page.getByRole("button", { name: "Apply all (3)" }).click();
  await fake(page, (f) => f.replaceText("nw-02", "PREAMBLE EDITED BY LAWYER"));

  await page.getByRole("button", { name: "Reject this run" }).click();
  await page.getByRole("dialog").getByRole("button", { name: "Reject" }).click();

  await expect.poll(() => fake(page, (f) => f.paragraphText("nw-payment"))).toBe(PAYMENT);
  expect(await fake(page, (f) => f.paragraphText("nw-02"))).toBe("PREAMBLE EDITED BY LAWYER");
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
