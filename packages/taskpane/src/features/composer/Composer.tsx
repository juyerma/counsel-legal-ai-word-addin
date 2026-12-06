import { Button, makeStyles } from "@fluentui/react-components";
import { Add16Regular, ArrowUp16Filled, Stop16Filled } from "@fluentui/react-icons";
import type { AgentInfo, LibrarySearchResult } from "@counsel/shared";
import {
  forwardRef,
  useEffect,
  useId,
  useImperativeHandle,
  useLayoutEffect,
  useMemo,
  useRef,
  useState,
  type ChangeEvent,
  type KeyboardEvent,
} from "react";
import { useStore, type StoreApi } from "zustand";
import { MAX_SOURCES, type ComposerState, type SourceRef } from "../../composer/composerStore";
import { t } from "../../strings/t";
import { AgentChip } from "./AgentChip";
import { PickerMenu, pickerOptionId, type PickerOption } from "./PickerMenu";
import { SourceChip } from "./SourceChip";

const useStyles = makeStyles({
  root: { position: "relative" },
  box: {
    display: "flex",
    flexDirection: "column",
    gap: "6px",
    padding: "10px 10px 8px 12px",
    border: "1px solid var(--c-line)",
    borderRadius: "var(--c-radius-composer)",
    backgroundColor: "var(--c-surface)",
    boxShadow: "0 1px 2px rgba(0, 0, 0, 0.04)",
    ":focus-within": { border: "1px solid var(--c-muted)" },
  },
  chips: { display: "flex", flexWrap: "wrap", gap: "6px" },
  textarea: {
    display: "block",
    width: "100%",
    minHeight: "40px",
    maxHeight: "160px",
    margin: 0,
    padding: 0,
    boxSizing: "border-box",
    overflowY: "auto",
    resize: "none",
    border: "none",
    outline: "none",
    backgroundColor: "transparent",
    color: "var(--c-ink)",
    fontFamily: "inherit",
    fontSize: "13px",
    lineHeight: "20px",
    "::placeholder": { color: "var(--c-muted)", opacity: 1 },
  },
  toolbar: { display: "flex", alignItems: "center", justifyContent: "space-between" },
});

/** The textarea grows with its text up to this height, then scrolls. */
const MAX_HEIGHT_PX = 160;
const MIN_HEIGHT_PX = 40;

/**
 * The key belongs to an IME composition. WebKit (Word on Mac, Safari) fires compositionend before the keydown that
 * commits or cancels it, so that keydown has `isComposing` false and only `keyCode` 229 gives it away.
 */
export const isImeKey = (event: globalThis.KeyboardEvent) => event.isComposing || event.keyCode === 229;

/** An `@` at the start or after whitespace, then the text typed after it up to the caret. */
const MENTION = /(?:^|\s)@([^\s@]*)$/;

type Mention = { start: number; query: string };

/** The `@mention` the caret is in, if any. */
function mentionAt(text: string, caret: number): Mention | undefined {
  const match = MENTION.exec(text.slice(0, caret));
  if (match === null) return undefined;
  const query = match[1] ?? "";
  return { start: caret - query.length - 1, query };
}

/** The most Library documents the picker lists. */
const MAX_PICKER_DOCUMENTS = 6;

/** `query` is lower case. */
const agentMatches = (agent: AgentInfo, query: string) =>
  agent.name.toLowerCase().includes(query) || agent.id.toLowerCase().includes(query);

const documentMatches = (doc: LibrarySearchResult, query: string) =>
  doc.title.toLowerCase().includes(query) || doc.fileName.toLowerCase().includes(query);

/** Newest first, undated last. */
function newestFirst(a: LibrarySearchResult, b: LibrarySearchResult): number {
  const [x, y] = [a.date ?? "", b.date ?? ""];
  if (x === y) return 0;
  return x < y ? 1 : -1;
}

/**
 * The documents matching `query` on title or file name, at most `MAX_PICKER_DOCUMENTS`: the matter's first, each part
 * newest first (so "term" lists the latest term sheet first); ties keep the Library's order.
 */
function pickerDocuments(
  docs: readonly LibrarySearchResult[],
  query: string,
  matterId: string | undefined,
): LibrarySearchResult[] {
  const inMatter = (doc: LibrarySearchResult) => (matterId !== undefined && doc.matter === matterId ? 0 : 1);
  return docs
    .filter((doc) => documentMatches(doc, query))
    .sort((a, b) => inMatter(a) - inMatter(b) || newestFirst(a, b))
    .slice(0, MAX_PICKER_DOCUMENTS);
}

const sourceRef = ({ id, title, fileName, type }: LibrarySearchResult): SourceRef => ({ id, title, fileName, type });

export type ComposerInput = { prompt: string; agent?: AgentInfo; sources: SourceRef[] };

export type ComposerProps = {
  /** What the lawyer is composing: the composer shows it and writes every edit and pick to it. */
  store: StoreApi<ComposerState>;
  /**
   * The service's catalog; the picker offers the agents that run in Word. Undefined while it loads: the textbox is
   * read-only (and `+` disabled) until then, so an `@` typed at once finds its agent.
   */
  agents: readonly AgentInfo[] | undefined;
  /** The Library's documents, which the picker offers; undefined until they load. */
  docs: readonly LibrarySearchResult[] | undefined;
  /** The document's matter: its documents come first in the picker. */
  matterId?: string;
  /** A run is starting or streaming: Send becomes Stop. */
  active: boolean;
  /**
   * While a run is active, Esc anywhere in the pane stops it, unless something (the picker, an IME, the question card)
   * handled it. True by default; false while the composer's tab is hidden, so Esc is left to the tab that is shown.
   */
  listensForEsc?: boolean;
  /** False while nothing can be sent (the service is lost): Send is disabled, and the prompt and chips stay. */
  canSend?: boolean;
  /** Sends what the store holds; the composer leaves it to the caller to empty the store once the run starts. */
  onSend: (input: ComposerInput) => void;
  onStop: () => void;
};

export type ComposerHandle = {
  /** Focuses the prompt. */
  focus(): void;
};

/**
 * The message box docked under the thread, controlled by its store. `@` opens the picker filtered by the text typed
 * after it, and `+` opens it unfiltered: agents and Library documents. The agent picked becomes the agent chip (an
 * empty prompt gets its starter prompt); a document picked becomes a source chip. Enter sends (IME-safe) and
 * Shift+Enter adds a newline.
 */
export const Composer = forwardRef<ComposerHandle, ComposerProps>(function Composer(
  { store, agents, docs, matterId, active, listensForEsc = true, canSend = true, onSend, onStop },
  ref,
) {
  const styles = useStyles();
  const menuId = useId();
  const textarea = useRef<HTMLTextAreaElement>(null);
  const text = useStore(store, (state) => state.text);
  const agent = useStore(store, (state) => state.agent);
  const sources = useStore(store, (state) => state.sources);
  const [caret, setCaret] = useState(text.length);
  const [highlight, setHighlight] = useState(0);
  /** The picker is only offered while the textbox has focus. */
  const [focused, setFocused] = useState(false);
  /** Where the `@` is whose picker Esc closed; that picker stays closed. */
  const [dismissedAt, setDismissedAt] = useState<number>();
  /** `+` opened the picker; typing, Esc, a pick or leaving the textbox closes it. */
  const [plusOpen, setPlusOpen] = useState(false);
  /** The caret to restore after the next render, once React has written the new text. */
  const pendingCaret = useRef<number>();
  /** The text as the composer last wrote it to the store; any other text was written from outside. */
  const ownText = useRef(text);

  const wordAgents = useMemo(() => (agents ?? []).filter((a) => a.hosts.includes("word")), [agents]);
  const mention = mentionAt(text, caret);
  /** The text the picker filters by; undefined while it's closed. */
  const query = !focused
    ? undefined
    : plusOpen
      ? ""
      : mention !== undefined && mention.start !== dismissedAt
        ? mention.query.toLowerCase()
        : undefined;
  const full = sources.length >= MAX_SOURCES;
  const options: PickerOption[] =
    query === undefined
      ? []
      : [
          ...wordAgents.filter((a) => agentMatches(a, query)).map((a): PickerOption => ({ kind: "agent", agent: a })),
          ...pickerDocuments(docs ?? [], query, matterId).map((doc): PickerOption => {
            const attached = sources.some((source) => source.id === doc.id);
            return { kind: "document", doc, attached, disabled: attached || full };
          }),
        ];
  const pickerOpen = options.length > 0;
  const activeIndex = Math.min(highlight, options.length - 1);
  const activeOption = pickerOpen ? options[activeIndex] : undefined;

  useLayoutEffect(() => {
    const el = textarea.current;
    if (el === null) return;
    el.style.height = "auto";
    el.style.height = `${Math.max(MIN_HEIGHT_PX, Math.min(el.scrollHeight, MAX_HEIGHT_PX))}px`;
  }, [text]);

  // Text written from outside (a reset after a send, Run, a prompt pill): the caret goes to its end and the picker
  // starts afresh.
  useLayoutEffect(() => {
    if (text === ownText.current) return;
    ownText.current = text;
    setCaret(text.length);
    pendingCaret.current = text.length;
    setDismissedAt(undefined);
    setPlusOpen(false);
  }, [text]);

  useLayoutEffect(() => {
    const at = pendingCaret.current;
    if (at === undefined) return;
    pendingCaret.current = undefined;
    textarea.current?.setSelectionRange(at, at);
  });

  // Esc stops the active run from anywhere in the pane, unless something (the picker, an IME) handled it.
  useEffect(() => {
    if (!active || !listensForEsc) return;
    const onKeyDown = (event: globalThis.KeyboardEvent) => {
      if (event.key === "Escape" && !event.defaultPrevented && !isImeKey(event)) onStop();
    };
    window.addEventListener("keydown", onKeyDown);
    return () => window.removeEventListener("keydown", onKeyDown);
  }, [active, listensForEsc, onStop]);

  const writeText = (next: string) => {
    ownText.current = next;
    store.getState().setText(next);
  };

  const replaceText = (next: string, at: number) => {
    writeText(next);
    setCaret(at);
    pendingCaret.current = at;
  };

  useImperativeHandle(ref, () => ({ focus: () => textarea.current?.focus() }), []);

  /** Closes the picker, and keeps an `@` picker at the caret closed. */
  const closePicker = () => {
    setPlusOpen(false);
    setDismissedAt(mention?.start);
  };

  const pick = (option: PickerOption) => {
    if (option.kind === "document" && option.disabled) return;
    // From `@`, the pick replaces the `@filter` text; from `+`, the prompt stays as written.
    const filter = plusOpen ? undefined : mention;
    const rest = filter === undefined ? text : text.slice(0, filter.start) + text.slice(caret);
    const at = filter === undefined ? caret : filter.start;
    if (filter === undefined) closePicker();
    else setDismissedAt(undefined);
    if (option.kind === "agent") {
      store.getState().setAgent(option.agent);
      if (rest.trim() === "") replaceText(option.agent.starterPrompt, option.agent.starterPrompt.length);
      else replaceText(rest, at);
    } else {
      store.getState().addSource(sourceRef(option.doc));
      replaceText(rest, at);
    }
    textarea.current?.focus();
  };

  const openPicker = () => {
    setPlusOpen(true);
    setHighlight(0);
    textarea.current?.focus();
  };

  const send = () => {
    const prompt = text.trim();
    if (prompt === "" || active || !canSend) return;
    onSend(agent === undefined ? { prompt, sources } : { prompt, agent, sources });
  };

  /** Removes a chip; focus goes back to the prompt rather than falling to the page. */
  const removeChip = (remove: () => void) => {
    remove();
    textarea.current?.focus();
  };

  const onChange = (event: ChangeEvent<HTMLTextAreaElement>) => {
    const { value, selectionStart } = event.target;
    writeText(value);
    setCaret(selectionStart);
    setHighlight(0);
    setPlusOpen(false);
    if (mentionAt(value, selectionStart)?.start !== dismissedAt) setDismissedAt(undefined);
  };

  const onKeyDown = (event: KeyboardEvent<HTMLTextAreaElement>) => {
    if (isImeKey(event.nativeEvent)) return;
    if (activeOption !== undefined) {
      switch (event.key) {
        case "ArrowDown":
          event.preventDefault();
          setHighlight((activeIndex + 1) % options.length);
          return;
        case "ArrowUp":
          event.preventDefault();
          setHighlight((activeIndex - 1 + options.length) % options.length);
          return;
        case "Enter":
          if (event.shiftKey) break;
          event.preventDefault();
          pick(activeOption);
          return;
        case "Escape":
          event.preventDefault();
          closePicker();
          return;
      }
    }
    // Backspace in an empty prompt removes the last chip: the last document, then the agent.
    if (event.key === "Backspace" && text === "" && (agent !== undefined || sources.length > 0)) {
      event.preventDefault();
      const last = sources.at(-1);
      if (last === undefined) store.getState().setAgent(undefined);
      else store.getState().removeSource(last.id);
      return;
    }
    if (event.key === "Enter" && !event.shiftKey) {
      event.preventDefault();
      send();
    }
  };

  return (
    <div className={styles.root}>
      {pickerOpen && (
        <PickerMenu
          id={menuId}
          options={options}
          activeIndex={activeIndex}
          full={full}
          onPick={pick}
          onActivate={setHighlight}
        />
      )}
      <div className={styles.box}>
        {(agent !== undefined || sources.length > 0) && (
          <div className={styles.chips}>
            {agent !== undefined && (
              <AgentChip name={agent.name} onRemove={() => removeChip(() => store.getState().setAgent(undefined))} />
            )}
            {sources.map((source) => (
              <SourceChip
                key={source.id}
                title={source.title}
                fileName={source.fileName}
                onRemove={() => removeChip(() => store.getState().removeSource(source.id))}
              />
            ))}
          </div>
        )}
        <textarea
          ref={textarea}
          className={styles.textarea}
          rows={2}
          value={text}
          aria-label={t("composer.label")}
          placeholder={t("composer.placeholder")}
          readOnly={agents === undefined}
          aria-busy={agents === undefined}
          aria-autocomplete="list"
          aria-controls={pickerOpen ? menuId : undefined}
          aria-activedescendant={activeOption === undefined ? undefined : pickerOptionId(menuId, activeOption)}
          onChange={onChange}
          onSelect={(event) => setCaret(event.currentTarget.selectionStart)}
          onFocus={() => setFocused(true)}
          onBlur={() => {
            setFocused(false);
            setPlusOpen(false);
          }}
          onKeyDown={onKeyDown}
        />
        <div className={styles.toolbar}>
          <Button
            appearance="subtle"
            shape="circular"
            icon={<Add16Regular />}
            aria-label={t("composer.add")}
            aria-haspopup="listbox"
            aria-expanded={pickerOpen}
            disabled={agents === undefined}
            onClick={openPicker}
          />
          {active ? (
            <Button
              appearance="primary"
              shape="circular"
              icon={<Stop16Filled />}
              aria-label={t("composer.stop")}
              onClick={onStop}
            />
          ) : (
            <Button
              appearance="primary"
              shape="circular"
              icon={<ArrowUp16Filled />}
              aria-label={t("composer.send")}
              disabled={text.trim() === "" || !canSend}
              onClick={send}
            />
          )}
        </div>
      </div>
    </div>
  );
});
