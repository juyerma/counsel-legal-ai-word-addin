import { FluentProvider, webLightTheme } from "@fluentui/react-components";
import type { AgentInfo } from "@counsel/shared";
import { act, cleanup, fireEvent, render, screen, within } from "@testing-library/react";
import { afterEach, describe, expect, test, vi } from "vitest";
import { Composer, type ComposerProps } from "../src/features/composer/Composer";
import { t } from "../src/strings/t";
import { conformer } from "./threadHarness";

const ndaReviewer: AgentInfo = {
  ...conformer,
  id: "nda-reviewer",
  name: "NDA Reviewer",
  description: "Reviews an NDA against the playbook",
  starterPrompt: "Review this NDA against our playbook.",
};
const emailBrief: AgentInfo = {
  ...conformer,
  id: "email-brief",
  name: "Email Brief",
  description: "Briefs an email thread",
  hosts: ["outlook-read"],
  starterPrompt: "Brief this email.",
};

function renderComposer(props: Partial<ComposerProps> = {}) {
  const onSend = vi.fn<ComposerProps["onSend"]>();
  const onStop = vi.fn<ComposerProps["onStop"]>();
  const all: ComposerProps = {
    agents: [conformer, ndaReviewer, emailBrief],
    active: false,
    onSend,
    onStop,
    ...props,
  };
  const view = render(
    <FluentProvider theme={webLightTheme}>
      <Composer {...all} />
    </FluentProvider>,
  );
  const rerender = (next: Partial<ComposerProps>) =>
    view.rerender(
      <FluentProvider theme={webLightTheme}>
        <Composer {...all} {...next} />
      </FluentProvider>,
    );
  return { onSend, onStop, rerender };
}

const textbox = () => screen.getByRole<HTMLTextAreaElement>("textbox", { name: "Ask Counsel anything" });
/** Focuses the textbox and sets its value as typing would, with the caret at the end. */
function type(el: HTMLTextAreaElement, value: string) {
  act(() => el.focus());
  fireEvent.change(el, { target: { value } });
}
const menu = () => screen.queryByRole("listbox", { name: "Agents" });
const optionNames = () => within(menu()!).getAllByRole("option").map((o) => o.textContent);
const selectedOption = () =>
  within(menu()!)
    .getAllByRole("option")
    .find((o) => o.getAttribute("aria-selected") === "true");
const chip = (name: string) => screen.queryByText(name);
const sendButton = () => screen.queryByRole<HTMLButtonElement>("button", { name: t("composer.send") });
const stopButton = () => screen.queryByRole<HTMLButtonElement>("button", { name: t("composer.stop") });

/** Picks the conformer from the `@` menu. */
function pickConformer() {
  type(textbox(), "@term");
  fireEvent.keyDown(textbox(), { key: "Enter" });
}

afterEach(() => {
  cleanup();
});

describe("Composer", () => {
  test("is named Ask Counsel anything and says how to add an agent", () => {
    renderComposer();
    expect(textbox().placeholder).toBe("Ask Counsel anything. Type @ to add an agent.");
    expect(menu()).toBeNull();
  });

  test("@ opens the agent menu; Enter picks the agent as a chip and fills its starter prompt", () => {
    renderComposer();
    type(textbox(), "@term");
    expect(menu()).not.toBeNull();
    fireEvent.keyDown(textbox(), { key: "Enter" });
    expect(chip("Term Sheet Conformer")).not.toBeNull();
    expect(textbox().value).toBe("Conform this document to the attached term sheet.");
    expect(menu()).toBeNull();
  });

  test("the menu lists the Word agents matching the text after @; ↑↓ move and a click picks", () => {
    renderComposer();
    type(textbox(), "@");
    expect(optionNames()).toEqual([
      expect.stringContaining("Term Sheet Conformer"),
      expect.stringContaining("NDA Reviewer"),
    ]);
    expect(selectedOption()?.textContent).toContain("Term Sheet Conformer");

    fireEvent.keyDown(textbox(), { key: "ArrowDown" });
    expect(selectedOption()?.textContent).toContain("NDA Reviewer");
    expect(textbox().getAttribute("aria-activedescendant")).toBe(selectedOption()?.id);
    fireEvent.keyDown(textbox(), { key: "ArrowDown" });
    expect(selectedOption()?.textContent).toContain("Term Sheet Conformer");
    fireEvent.keyDown(textbox(), { key: "ArrowUp" });
    expect(selectedOption()?.textContent).toContain("NDA Reviewer");

    type(textbox(), "@nda");
    expect(optionNames()).toEqual([expect.stringContaining("NDA Reviewer")]);
    type(textbox(), "@email");
    expect(menu()).toBeNull();

    type(textbox(), "@nd");
    fireEvent.click(within(menu()!).getByRole("option"));
    expect(chip("NDA Reviewer")).not.toBeNull();
    expect(textbox().value).toBe("Review this NDA against our playbook.");
  });

  test("the menu closes when focus leaves the composer; a mouse pick keeps focus in the textbox", () => {
    render(
      <FluentProvider theme={webLightTheme}>
        <Composer agents={[conformer, ndaReviewer]} active={false} onSend={vi.fn()} onStop={vi.fn()} />
        <button type="button">Elsewhere</button>
      </FluentProvider>,
    );
    type(textbox(), "@");
    expect(menu()).not.toBeNull();

    act(() => screen.getByRole("button", { name: "Elsewhere" }).focus());
    expect(menu()).toBeNull();

    // Back in the textbox with the caret still after the @, the menu is offered again.
    act(() => textbox().focus());
    expect(menu()).not.toBeNull();

    const option = within(menu()!).getAllByRole("option")[1]!;
    const notPrevented = fireEvent.mouseDown(option);
    expect(notPrevented).toBe(false);
    expect(chip("NDA Reviewer")).not.toBeNull();
    expect(textbox().value).toBe("Review this NDA against our playbook.");
    expect(document.activeElement).toBe(textbox());
  });

  test("picking an agent keeps the prompt already written, without the @ text", () => {
    renderComposer();
    type(textbox(), "Check the payment terms @ter");
    fireEvent.keyDown(textbox(), { key: "Enter" });
    expect(chip("Term Sheet Conformer")).not.toBeNull();
    expect(textbox().value).toBe("Check the payment terms ");
  });

  test("@ inside a word doesn't open the menu", () => {
    renderComposer();
    type(textbox(), "notice@term");
    expect(menu()).toBeNull();
  });

  test("Esc closes the menu and keeps the text", () => {
    const { onSend, onStop } = renderComposer();
    type(textbox(), "@term");
    fireEvent.keyDown(textbox(), { key: "Escape" });
    expect(menu()).toBeNull();
    expect(textbox().value).toBe("@term");
    expect(onStop).not.toHaveBeenCalled();

    // The menu stays closed for this @; Enter then sends the text as written.
    fireEvent.keyDown(textbox(), { key: "Enter" });
    expect(onSend).toHaveBeenCalledWith({ prompt: "@term" });
  });

  test("Backspace in an empty prompt removes the agent chip", () => {
    renderComposer();
    pickConformer();
    type(textbox(), "Conform");
    fireEvent.keyDown(textbox(), { key: "Backspace" });
    expect(chip("Term Sheet Conformer")).not.toBeNull();

    type(textbox(), "");
    fireEvent.keyDown(textbox(), { key: "Backspace" });
    expect(chip("Term Sheet Conformer")).toBeNull();
  });

  test("the chip's remove button removes the agent", () => {
    renderComposer();
    pickConformer();
    fireEvent.click(screen.getByRole("button", { name: t("composer.removeAgent", { name: "Term Sheet Conformer" }) }));
    expect(chip("Term Sheet Conformer")).toBeNull();
    expect(textbox().value).toBe("Conform this document to the attached term sheet.");
  });

  test("Enter sends the prompt with the agent and clears the composer; Shift+Enter adds a newline", () => {
    const { onSend } = renderComposer();
    pickConformer();

    const shiftNotPrevented = fireEvent.keyDown(textbox(), { key: "Enter", shiftKey: true });
    expect(shiftNotPrevented).toBe(true);
    expect(onSend).not.toHaveBeenCalled();

    const notPrevented = fireEvent.keyDown(textbox(), { key: "Enter" });
    expect(notPrevented).toBe(false);
    expect(onSend).toHaveBeenCalledWith({
      prompt: "Conform this document to the attached term sheet.",
      agent: conformer,
    });
    expect(textbox().value).toBe("");
    expect(chip("Term Sheet Conformer")).toBeNull();
  });

  test("an empty prompt can't be sent", () => {
    const { onSend } = renderComposer();
    expect(sendButton()?.disabled).toBe(true);
    type(textbox(), "   ");
    fireEvent.keyDown(textbox(), { key: "Enter" });
    expect(onSend).not.toHaveBeenCalled();

    type(textbox(), " What is the term? ");
    fireEvent.click(sendButton()!);
    expect(onSend).toHaveBeenCalledWith({ prompt: "What is the term?" });
  });

  test("while it can't send, Send is disabled and Enter keeps the prompt and its agent", () => {
    const { onSend, rerender } = renderComposer({ canSend: false });
    pickConformer();
    expect(sendButton()?.disabled).toBe(true);
    fireEvent.keyDown(textbox(), { key: "Enter" });
    expect(onSend).not.toHaveBeenCalled();
    expect(textbox().value).toBe("Conform this document to the attached term sheet.");
    expect(chip("Term Sheet Conformer")).toBeTruthy();

    rerender({ canSend: true });
    fireEvent.click(sendButton()!);
    expect(onSend).toHaveBeenCalledWith({
      prompt: "Conform this document to the attached term sheet.",
      agent: conformer,
    });
  });

  test("Send becomes Stop while active, and Esc stops", () => {
    const { onSend, onStop, rerender } = renderComposer();
    expect(stopButton()).toBeNull();

    rerender({ active: true });
    expect(sendButton()).toBeNull();
    fireEvent.click(stopButton()!);
    expect(onStop).toHaveBeenCalledTimes(1);

    // Esc stops from anywhere in the pane.
    fireEvent.keyDown(document.body, { key: "Escape" });
    expect(onStop).toHaveBeenCalledTimes(2);

    // Enter doesn't send while a run is active.
    type(textbox(), "Next question");
    fireEvent.keyDown(textbox(), { key: "Enter" });
    expect(onSend).not.toHaveBeenCalled();

    rerender({ active: false });
    expect(sendButton()).not.toBeNull();
    fireEvent.keyDown(document.body, { key: "Escape" });
    expect(onStop).toHaveBeenCalledTimes(2);
  });

  test("Esc that closes the menu doesn't stop the run", () => {
    const { onStop } = renderComposer({ active: true });
    type(textbox(), "@term");
    fireEvent.keyDown(textbox(), { key: "Escape" });
    expect(menu()).toBeNull();
    expect(onStop).not.toHaveBeenCalled();
  });

  // WebKit (Word on Mac, Safari) fires compositionend before the keydown that commits or cancels the composition,
  // which then has isComposing false and keyCode 229; other engines report isComposing true.
  const imeKeys = [
    { name: "isComposing", init: { isComposing: true } },
    { name: "keyCode 229", init: { keyCode: 229 } },
  ];

  test.each(imeKeys)("Enter that commits an IME composition ($name) doesn't send or pick", ({ init }) => {
    const { onSend } = renderComposer();
    type(textbox(), "契約の期間は");
    const notPrevented = fireEvent.keyDown(textbox(), { key: "Enter", ...init });
    expect(notPrevented).toBe(true);
    expect(onSend).not.toHaveBeenCalled();

    type(textbox(), "@term");
    fireEvent.keyDown(textbox(), { key: "Enter", ...init });
    expect(screen.queryByRole("button", { name: /^Remove / })).toBeNull();
    expect(textbox().value).toBe("@term");
    expect(menu()).not.toBeNull();
  });

  test.each(imeKeys)("Esc that cancels an IME composition ($name) doesn't stop the run", ({ init }) => {
    const { onStop } = renderComposer({ active: true });
    fireEvent.keyDown(textbox(), { key: "Escape", ...init });
    expect(onStop).not.toHaveBeenCalled();
  });
});
