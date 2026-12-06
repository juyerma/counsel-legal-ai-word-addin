import { cleanup, render, screen } from "@testing-library/react";
import { afterEach, expect, test } from "vitest";
import { RedlinePreview } from "../src/features/suggestions/RedlinePreview";

afterEach(cleanup);

const redline = () => screen.getByTestId("redline");

test("redline preview trims context and labels changes", () => {
  render(
    <RedlinePreview
      baseText={"A".repeat(100) + " within thirty (30) days."}
      ops={[{ start: 108, end: 114, insert: "forty-five" }]}
    />,
  );
  expect(screen.getByLabelText("deleted: thirty; inserted: forty-five")).toBeTruthy();
  expect(redline().textContent?.startsWith("…")).toBe(true);
  expect(redline().textContent?.endsWith("…")).toBe(false);
});

test("deletions are struck through and insertions underlined, one label per change", () => {
  const baseText = "Customer shall pay each invoice within thirty (30) days of receipt.";
  const thirty = baseText.indexOf("thirty");
  const thirtyDigits = baseText.indexOf("30");
  const receipt = baseText.indexOf(" of receipt");
  render(
    <RedlinePreview
      baseText={baseText}
      ops={[
        { start: thirty, end: thirty + 6, insert: "forty-five" },
        { start: thirtyDigits, end: thirtyDigits + 2, insert: "45" },
        { start: receipt, end: receipt + 11, insert: "" },
        { start: baseText.length - 1, end: baseText.length - 1, insert: " of a valid invoice" },
      ]}
    />,
  );

  expect([...redline().querySelectorAll("del")].map((el) => el.textContent)).toEqual(["thirty", "30", " of receipt"]);
  expect([...redline().querySelectorAll("ins")].map((el) => el.textContent)).toEqual([
    "forty-five",
    "45",
    " of a valid invoice",
  ]);
  expect(screen.getByLabelText("deleted: 30; inserted: 45")).toBeTruthy();
  expect(screen.getByLabelText("deleted: of receipt")).toBeTruthy();
  expect(screen.getByLabelText("inserted: of a valid invoice")).toBeTruthy();
  // Short enough to show whole: no ellipsis at either end.
  expect(redline().textContent).toBe(
    "Customer shall pay each invoice within thirtyforty-five (3045) days of receipt of a valid invoice.",
  );
});

test("a long stretch between two changes is cut to its ends", () => {
  const middle = "x".repeat(400);
  const baseText = `Start one ${middle} two end.`;
  const one = baseText.indexOf("one");
  const two = baseText.indexOf("two");
  render(
    <RedlinePreview
      baseText={baseText}
      ops={[
        { start: one, end: one + 3, insert: "1" },
        { start: two, end: two + 3, insert: "2" },
      ]}
    />,
  );

  const text = redline().textContent ?? "";
  expect(text.startsWith("Start one1 ")).toBe(true);
  expect(text.endsWith(" two2 end.")).toBe(true);
  expect(text).toContain("…");
  expect(text.length).toBeLessThan(200);
});

test("the paragraph is text, never markup", () => {
  render(<RedlinePreview baseText="Pay <b>now</b>." ops={[{ start: 4, end: 7, insert: "<i>" }]} />);
  expect(redline().textContent).toBe("Pay <b><i>now</b>.");
  expect(redline().querySelector("b, i")).toBeNull();
});
