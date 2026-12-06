import { FluentProvider, webLightTheme } from "@fluentui/react-components";
import type { AgentInfo } from "@counsel/shared";
import { act, cleanup, fireEvent, render, screen, within } from "@testing-library/react";
import { afterEach, describe, expect, test, vi } from "vitest";
import { createComposerStore, type SourceRef } from "../src/composer/composerStore";
import { Composer, type ComposerProps } from "../src/features/composer/Composer";
import { t } from "../src/strings/t";
import { conformer, libraryDocs, sourceOf, termSheetV2, termSheetV3 } from "./threadHarness";

// The real catalog lists Key Terms Summary before the conformer, and "term" matches both.
const keyTerms: AgentInfo = {
  ...conformer,
  id: "key-terms-summary",
  name: "Key Terms Summary",
  description: "Lists the key terms with citations",
  hosts: ["word", "outlook-read"],
  starterPrompt: "Summarize the key terms of this document.",
};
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

const STARTER = "Conform this document to the attached term sheet.";

function renderComposer(props: Partial<ComposerProps> = {}) {
  const onSend = vi.fn<ComposerProps["onSend"]>();
  const onStop = vi.fn<ComposerProps["onStop"]>();
  const all: ComposerProps = {
    store: createComposerStore(),
    agents: [keyTerms, conformer, ndaReviewer, emailBrief],
    docs: libraryDocs,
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
  return { store: all.store, onSend, onStop, rerender };
}

const textbox = () => screen.getByRole<HTMLTextAreaElement>("textbox", { name: "Ask Counsel anything" });
/** Focuses the textbox and sets its value as typing would, with the caret at the end. */
function type(el: HTMLTextAreaElement, value: string) {
  act(() => el.focus());
  fireEvent.change(el, { target: { value } });
}
const picker = () => screen.queryByRole("listbox", { name: "Agents and documents" });
function group(name: "Agents" | "Documents") {
  const list = picker();
  if (list === null) throw new Error("The picker isn't open");
  return within(list).queryByRole("group", { name });
}
/** An option's label: its accessible name. */
const labelOf = (option: HTMLElement) =>
  document.getElementById(option.getAttribute("aria-labelledby") ?? "")?.textContent;
/** The labels of a group's options, in order; none when the group isn't shown. */
function labels(name: "Agents" | "Documents") {
  const found = group(name);
  return found === null ? [] : within(found).getAllByRole("option").map(labelOf);
}
const option = (name: string) => within(picker()!).getByRole("option", { name });
const activeOption = () =>
  within(picker()!)
    .getAllByRole("option")
    .find((o) => o.getAttribute("aria-selected") === "true");
const chip = (name: string) => screen.queryByText(name);
const addButton = () => screen.getByRole<HTMLButtonElement>("button", { name: "Add an agent or document" });
const sendButton = () => screen.queryByRole<HTMLButtonElement>("button", { name: t("composer.send") });
const stopButton = () => screen.queryByRole<HTMLButtonElement>("button", { name: t("composer.stop") });
const FULL = "You can attach up to 10 documents.";

/** Picks the conformer from the `@` picker ("term" would also match Key Terms Summary, listed first). */
function pickConformer() {
  type(textbox(), "@conform");
  fireEvent.keyDown(textbox(), { key: "Enter" });
}

/** Ten attached documents, none of them in the Library fixture. */
const tenSources: SourceRef[] = Array.from({ length: 10 }, (_, i) => ({
  id: `doc-${i + 1}`,
  title: `Document ${i + 1}`,
  fileName: `Document ${i + 1}.pdf`,
  type: "other",
}));

afterEach(() => {
  cleanup();
});

describe("Composer", () => {
  test("is named Ask Counsel anything and says how to add an agent or a document", () => {
    renderComposer();
    expect(textbox().placeholder).toBe("Ask Counsel anything. Type @ to add an agent or document.");
    expect(picker()).toBeNull();
  });

  test("@ opens the picker; Enter picks the agent as a chip and fills its starter prompt", () => {
    renderComposer();
    pickConformer();
    expect(chip("Term Sheet Conformer")).not.toBeNull();
    expect(textbox().value).toBe(STARTER);
    expect(picker()).toBeNull();
  });

  test("@ shows Agents and Documents, and typing filters both", () => {
    renderComposer();
    type(textbox(), "@");
    expect(labels("Agents")).toEqual(["Key Terms Summary", "Term Sheet Conformer", "NDA Reviewer"]);
    // Newest first, at most six.
    expect(labels("Documents")).toEqual([
      "Term Sheet v3.pdf",
      "RE Fairway pricing.msg",
      "Term Sheet v2.pdf",
      "Supply MSA playbook (buy-side).docx",
      "Clause bank 2026.docx",
      "Harbor Lane call notes.docx",
    ]);

    // The Library lists v2 before v3 (by title); the latest comes first.
    type(textbox(), "@term");
    expect(labels("Agents")).toEqual(["Key Terms Summary", "Term Sheet Conformer"]);
    expect(labels("Documents")).toEqual(["Term Sheet v3.pdf", "Term Sheet v2.pdf"]);

    // A document's title matches too, in any case; a group with nothing matching isn't shown.
    type(textbox(), "@EMAIL");
    expect(group("Agents")).toBeNull();
    expect(labels("Documents")).toEqual(["RE Fairway pricing.msg"]);

    type(textbox(), "@nothing-matches");
    expect(picker()).toBeNull();
  });

  test("the current matter's documents come first, even when older", () => {
    const { rerender } = renderComposer();
    type(textbox(), "@nda");
    expect(labels("Agents")).toEqual(["NDA Reviewer"]);
    expect(labels("Documents")).toEqual(["Mutual NDA playbook.docx", "Northwind Analytics NDA 2024.pdf"]);

    rerender({ matterId: "harbor-lane" });
    expect(labels("Documents")).toEqual(["Northwind Analytics NDA 2024.pdf", "Mutual NDA playbook.docx"]);
    type(textbox(), "@");
    expect(labels("Documents")).toEqual([
      "Harbor Lane call notes.docx",
      "Northwind Analytics NDA 2024.pdf",
      "Term Sheet v3.pdf",
      "RE Fairway pricing.msg",
      "Term Sheet v2.pdf",
      "Supply MSA playbook (buy-side).docx",
    ]);
  });

  test("↑↓ move through agents then documents; a click picks", () => {
    renderComposer({ docs: [termSheetV3] });
    type(textbox(), "@");
    expect(labelOf(activeOption()!)).toBe("Key Terms Summary");

    fireEvent.keyDown(textbox(), { key: "ArrowDown" });
    expect(labelOf(activeOption()!)).toBe("Term Sheet Conformer");
    expect(textbox().getAttribute("aria-activedescendant")).toBe(activeOption()?.id);
    fireEvent.keyDown(textbox(), { key: "ArrowDown" });
    fireEvent.keyDown(textbox(), { key: "ArrowDown" });
    expect(labelOf(activeOption()!)).toBe("Term Sheet v3.pdf");
    expect(textbox().getAttribute("aria-activedescendant")).toBe(activeOption()?.id);
    fireEvent.keyDown(textbox(), { key: "ArrowDown" });
    expect(labelOf(activeOption()!)).toBe("Key Terms Summary");
    fireEvent.keyDown(textbox(), { key: "ArrowUp" });
    expect(labelOf(activeOption()!)).toBe("Term Sheet v3.pdf");

    type(textbox(), "@nd");
    fireEvent.click(option("NDA Reviewer"));
    expect(chip("NDA Reviewer")).not.toBeNull();
    expect(textbox().value).toBe("Review this NDA against our playbook.");
  });

  test("the picker closes when focus leaves the composer; a mouse pick keeps focus in the textbox", () => {
    render(
      <FluentProvider theme={webLightTheme}>
        <Composer
          store={createComposerStore()}
          agents={[conformer, ndaReviewer]}
          docs={undefined}
          active={false}
          onSend={vi.fn()}
          onStop={vi.fn()}
        />
        <button type="button">Elsewhere</button>
      </FluentProvider>,
    );
    type(textbox(), "@");
    expect(picker()).not.toBeNull();
    // Documents still loading: only agents.
    expect(group("Documents")).toBeNull();

    act(() => screen.getByRole("button", { name: "Elsewhere" }).focus());
    expect(picker()).toBeNull();

    // Back in the textbox with the caret still after the @, the picker is offered again.
    act(() => textbox().focus());
    expect(picker()).not.toBeNull();

    const notPrevented = fireEvent.mouseDown(option("NDA Reviewer"));
    expect(notPrevented).toBe(false);
    expect(chip("NDA Reviewer")).not.toBeNull();
    expect(textbox().value).toBe("Review this NDA against our playbook.");
    expect(document.activeElement).toBe(textbox());
  });

  test("pressing the picker outside an option, on a heading or its scroll box, keeps it open", () => {
    renderComposer();
    type(textbox(), "Check the renewal");
    fireEvent.click(addButton());
    // A browser moves focus on a press that isn't prevented, which closes the picker; jsdom doesn't, so this does.
    const press = (el: Element) => {
      if (fireEvent.mouseDown(el)) act(() => textbox().blur());
    };
    const list = picker()!;
    press(within(list).getByText(t("composer.documents")));
    expect(picker()).not.toBeNull();
    // The box that scrolls the list: its padding and its scrollbar.
    press(list.parentElement!);
    expect(picker()).not.toBeNull();
    expect(document.activeElement).toBe(textbox());
    // An option still picks.
    fireEvent.mouseDown(option("Term Sheet v3.pdf"));
    expect(chip("Term Sheet v3.pdf")).not.toBeNull();
  });

  test("picking an agent keeps the prompt already written, without the @ text", () => {
    renderComposer();
    type(textbox(), "Check the payment terms @confo");
    fireEvent.keyDown(textbox(), { key: "Enter" });
    expect(chip("Term Sheet Conformer")).not.toBeNull();
    expect(textbox().value).toBe("Check the payment terms ");
  });

  test("picking a document adds a source chip and removes the @ text", () => {
    const { store } = renderComposer();
    type(textbox(), "Compare with @v3");
    expect(labels("Documents")).toEqual(["Term Sheet v3.pdf"]);
    fireEvent.keyDown(textbox(), { key: "Enter" });

    expect(textbox().value).toBe("Compare with ");
    expect(picker()).toBeNull();
    expect(store.getState().sources).toEqual([sourceOf(termSheetV3)]);
    expect(chip("Term Sheet v3.pdf")).not.toBeNull();

    fireEvent.click(screen.getByRole("button", { name: "Remove Term Sheet v3.pdf" }));
    expect(store.getState().sources).toEqual([]);
    expect(chip("Term Sheet v3.pdf")).toBeNull();
    expect(document.activeElement).toBe(textbox());
  });

  test("+ opens the picker without typing @", () => {
    const { store } = renderComposer();
    type(textbox(), "Check the renewal");
    fireEvent.click(addButton());
    expect(document.activeElement).toBe(textbox());
    expect(labels("Agents")).toEqual(["Key Terms Summary", "Term Sheet Conformer", "NDA Reviewer"]);
    expect(labels("Documents")).toHaveLength(6);

    // Esc closes it.
    fireEvent.keyDown(textbox(), { key: "Escape" });
    expect(picker()).toBeNull();

    // A pick leaves the prompt as written.
    fireEvent.click(addButton());
    fireEvent.click(option("Term Sheet v3.pdf"));
    expect(store.getState().sources).toEqual([sourceOf(termSheetV3)]);
    expect(textbox().value).toBe("Check the renewal");
    expect(picker()).toBeNull();

    // Typing closes it: the text is the prompt, not a filter.
    fireEvent.click(addButton());
    type(textbox(), "Check the renewal term");
    expect(picker()).toBeNull();

    // An agent picked for an empty prompt fills its starter prompt.
    type(textbox(), "");
    fireEvent.click(addButton());
    fireEvent.click(option("Term Sheet Conformer"));
    expect(chip("Term Sheet Conformer")).not.toBeNull();
    expect(textbox().value).toBe(STARTER);
  });

  test("an attached document can't be added twice", () => {
    const store = createComposerStore();
    store.getState().addSource(sourceOf(termSheetV3));
    renderComposer({ store });
    type(textbox(), "@term");

    const attached = option("Term Sheet v3.pdf");
    expect(attached.getAttribute("aria-checked")).toBe("true");
    expect(attached.getAttribute("aria-disabled")).toBe("true");
    expect(option("Term Sheet v2.pdf").getAttribute("aria-checked")).toBe("false");
    expect(option("Term Sheet v2.pdf").getAttribute("aria-disabled")).toBeNull();
    expect(screen.queryByText(FULL)).toBeNull();

    fireEvent.click(attached);
    fireEvent.keyDown(textbox(), { key: "ArrowDown" });
    fireEvent.keyDown(textbox(), { key: "ArrowDown" });
    expect(activeOption()).toBe(attached);
    fireEvent.keyDown(textbox(), { key: "Enter" });
    expect(store.getState().sources).toEqual([sourceOf(termSheetV3)]);
    expect(textbox().value).toBe("@term");
    expect(picker()).not.toBeNull();

    fireEvent.click(option("Term Sheet v2.pdf"));
    expect(store.getState().sources).toEqual([sourceOf(termSheetV3), sourceOf(termSheetV2)]);
  });

  test("with ten documents attached, documents are disabled with the reason", () => {
    const store = createComposerStore();
    for (const source of tenSources) store.getState().addSource(source);
    const { onSend } = renderComposer({ store });
    type(textbox(), "@");

    const reason = screen.getByText(FULL);
    const docs = within(group("Documents")!).getAllByRole("option");
    expect(docs).toHaveLength(6);
    for (const doc of docs) {
      expect(doc.getAttribute("aria-disabled")).toBe("true");
      expect(doc.getAttribute("aria-describedby")?.split(" ")).toContain(reason.id);
    }
    fireEvent.click(option("Term Sheet v3.pdf"));
    expect(store.getState().sources).toEqual(tenSources);

    // Agents can still be picked, and the prompt sent with every document.
    expect(option("NDA Reviewer").getAttribute("aria-disabled")).toBeNull();
    fireEvent.click(option("NDA Reviewer"));
    fireEvent.keyDown(textbox(), { key: "Enter" });
    expect(onSend).toHaveBeenCalledWith({
      prompt: "Review this NDA against our playbook.",
      agent: ndaReviewer,
      sources: tenSources,
    });
  });

  test("@ inside a word doesn't open the picker", () => {
    renderComposer();
    type(textbox(), "notice@term");
    expect(picker()).toBeNull();
  });

  test("Esc closes the picker and keeps the text; after a reset, @ opens it again", () => {
    const { store, onSend, onStop } = renderComposer();
    type(textbox(), "@term");
    fireEvent.keyDown(textbox(), { key: "Escape" });
    expect(picker()).toBeNull();
    expect(textbox().value).toBe("@term");
    expect(onStop).not.toHaveBeenCalled();

    // The picker stays closed for this @; Enter then sends the text as written.
    fireEvent.keyDown(textbox(), { key: "Enter" });
    expect(onSend).toHaveBeenCalledWith({ prompt: "@term", sources: [] });

    act(() => store.getState().reset());
    type(textbox(), "@");
    expect(picker()).not.toBeNull();
  });

  test("shows what its store holds: text, agent and sources written from outside, and a reset", () => {
    const { store } = renderComposer();
    act(() => {
      store.getState().setAgent(conformer);
      store.getState().setText(STARTER);
      store.getState().addSource(sourceOf(termSheetV3));
    });
    expect(textbox().value).toBe(STARTER);
    expect(chip("Term Sheet Conformer")).not.toBeNull();
    expect(chip("Term Sheet v3.pdf")).not.toBeNull();

    act(() => store.getState().reset());
    expect(textbox().value).toBe("");
    expect(chip("Term Sheet Conformer")).toBeNull();
    expect(chip("Term Sheet v3.pdf")).toBeNull();
  });

  test("Backspace in an empty prompt removes the last chip", () => {
    const { store } = renderComposer();
    pickConformer();
    act(() => {
      store.getState().addSource(sourceOf(termSheetV3));
    });
    type(textbox(), "Conform");
    fireEvent.keyDown(textbox(), { key: "Backspace" });
    expect(chip("Term Sheet v3.pdf")).not.toBeNull();

    type(textbox(), "");
    fireEvent.keyDown(textbox(), { key: "Backspace" });
    expect(chip("Term Sheet v3.pdf")).toBeNull();
    expect(chip("Term Sheet Conformer")).not.toBeNull();
    fireEvent.keyDown(textbox(), { key: "Backspace" });
    expect(chip("Term Sheet Conformer")).toBeNull();
  });

  test("the chip's remove button removes the agent", () => {
    renderComposer();
    pickConformer();
    fireEvent.click(screen.getByRole("button", { name: t("composer.removeAgent", { name: "Term Sheet Conformer" }) }));
    expect(chip("Term Sheet Conformer")).toBeNull();
    expect(textbox().value).toBe(STARTER);
    expect(document.activeElement).toBe(textbox());
  });

  test("Enter sends the prompt with the agent and the sources; Shift+Enter adds a newline", () => {
    const { store, onSend } = renderComposer();
    pickConformer();
    act(() => {
      store.getState().addSource(sourceOf(termSheetV3));
    });

    const shiftNotPrevented = fireEvent.keyDown(textbox(), { key: "Enter", shiftKey: true });
    expect(shiftNotPrevented).toBe(true);
    expect(onSend).not.toHaveBeenCalled();

    const notPrevented = fireEvent.keyDown(textbox(), { key: "Enter" });
    expect(notPrevented).toBe(false);
    expect(onSend).toHaveBeenCalledWith({ prompt: STARTER, agent: conformer, sources: [sourceOf(termSheetV3)] });
  });

  test("an empty prompt can't be sent", () => {
    const { onSend } = renderComposer();
    expect(sendButton()?.disabled).toBe(true);
    type(textbox(), "   ");
    fireEvent.keyDown(textbox(), { key: "Enter" });
    expect(onSend).not.toHaveBeenCalled();

    type(textbox(), " What is the term? ");
    fireEvent.click(sendButton()!);
    expect(onSend).toHaveBeenCalledWith({ prompt: "What is the term?", sources: [] });
  });

  test("while it can't send, Send is disabled and Enter keeps the prompt and its agent", () => {
    const { onSend, rerender } = renderComposer({ canSend: false });
    pickConformer();
    expect(sendButton()?.disabled).toBe(true);
    fireEvent.keyDown(textbox(), { key: "Enter" });
    expect(onSend).not.toHaveBeenCalled();
    expect(textbox().value).toBe(STARTER);
    expect(chip("Term Sheet Conformer")).toBeTruthy();

    rerender({ canSend: true });
    fireEvent.click(sendButton()!);
    expect(onSend).toHaveBeenCalledWith({ prompt: STARTER, agent: conformer, sources: [] });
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

  test("while it doesn't listen for Esc, Esc doesn't stop the run, and Stop stays", () => {
    const { onStop, rerender } = renderComposer({ active: true, listensForEsc: false });
    fireEvent.keyDown(document.body, { key: "Escape" });
    expect(onStop).not.toHaveBeenCalled();
    expect(stopButton()).not.toBeNull();

    rerender({ active: true, listensForEsc: true });
    fireEvent.keyDown(document.body, { key: "Escape" });
    expect(onStop).toHaveBeenCalledTimes(1);
  });

  test("Esc that closes the picker doesn't stop the run", () => {
    const { onStop } = renderComposer({ active: true });
    type(textbox(), "@term");
    fireEvent.keyDown(textbox(), { key: "Escape" });
    expect(picker()).toBeNull();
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
    expect(picker()).not.toBeNull();
  });

  test.each(imeKeys)("Esc that cancels an IME composition ($name) doesn't stop the run", ({ init }) => {
    const { onStop } = renderComposer({ active: true });
    fireEvent.keyDown(textbox(), { key: "Escape", ...init });
    expect(onStop).not.toHaveBeenCalled();
  });
});
