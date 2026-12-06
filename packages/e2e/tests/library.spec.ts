import { expect, test } from "@playwright/test";
import { addFromLibrary, openPane, openTab, pickFromComposer, promptBox } from "./helpers";

test("the matter filters the Library", async ({ page }) => {
  await openPane(page);
  await page.getByRole("button", { name: "Matter: No matter" }).click();
  await page.getByRole("menuitemradio", { name: "Harbor Lane · Mutual NDA" }).click();
  await expect(page.getByRole("button", { name: "Matter: Harbor Lane · Mutual NDA" })).toBeVisible();

  await openTab(page, "Library");
  await page.getByRole("button", { name: "This matter", exact: true }).click();

  const results = page.getByRole("list", { name: "Library", exact: true }).getByRole("listitem");
  await expect(results).toHaveCount(3);
  await expect(results.filter({ hasText: "Harbor Lane · Mutual NDA" })).toHaveCount(3);
});

test("a document added in the Library goes with the run", async ({ page }) => {
  await openPane(page);
  await addFromLibrary(page, "term sheet", "Term Sheet v3.pdf");
  await openTab(page, "Threads");
  await expect(page.getByRole("button", { name: "Remove Term Sheet v3.pdf" })).toBeVisible();

  // "@term" would also match Key Terms Summary.
  await pickFromComposer(page, "conform", "Term Sheet Conformer");
  await promptBox(page).press("Enter");

  await expect(page.getByTestId("suggestion")).toHaveCount(3);
  await expect(page.getByTestId("user-message")).toContainText("Term Sheet v3.pdf");
  await expect(page.getByTestId("run")).toHaveAttribute("data-status", "completed");
  await expect(page.getByTestId("question-card")).toHaveCount(0);
  await expect(page.getByTestId("answered-questions")).toHaveCount(0);
});
