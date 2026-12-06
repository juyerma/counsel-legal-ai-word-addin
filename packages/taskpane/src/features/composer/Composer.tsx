import { Button, makeStyles } from "@fluentui/react-components";
import { ArrowUp16Filled, Stop16Filled } from "@fluentui/react-icons";
import type { AgentInfo } from "@counsel/shared";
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
import { t } from "../../strings/t";
import { AgentChip } from "./AgentChip";
import { agentOptionId, AgentMenu } from "./AgentMenu";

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
  toolbar: { display: "flex", justifyContent: "flex-end" },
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

const matches = (agent: AgentInfo, query: string) => {
  const q = query.toLowerCase();
  return agent.name.toLowerCase().includes(q) || agent.id.toLowerCase().includes(q);
};

export type ComposerInput = { prompt: string; agent?: AgentInfo };

export type ComposerProps = {
  /**
   * The service's catalog; the `@` menu offers the agents that run in Word. Undefined while it loads: the textbox is
   * read-only until then, so an `@` typed at once finds its agent.
   */
  agents: readonly AgentInfo[] | undefined;
  /** A run is starting or streaming: Send becomes Stop, and Esc anywhere stops. */
  active: boolean;
  /** False while nothing can be sent (the service is lost): Send is disabled, and the prompt and agent stay. */
  canSend?: boolean;
  onSend: (input: ComposerInput) => void;
  onStop: () => void;
};

export type ComposerHandle = {
  /** Replaces the prompt with `text` and focuses it, with the caret at the end; the agent chip stays. */
  fill(text: string): void;
  /** Focuses the prompt. */
  focus(): void;
};

/**
 * The message box docked under the thread. `@` opens the agent menu; the agent picked becomes a chip, and an empty
 * prompt gets its starter prompt. Enter sends (IME-safe) and Shift+Enter adds a newline.
 */
export const Composer = forwardRef<ComposerHandle, ComposerProps>(function Composer(
  { agents, active, canSend = true, onSend, onStop },
  ref,
) {
  const styles = useStyles();
  const menuId = useId();
  const textarea = useRef<HTMLTextAreaElement>(null);
  const [text, setText] = useState("");
  const [caret, setCaret] = useState(0);
  const [agent, setAgent] = useState<AgentInfo>();
  const [highlight, setHighlight] = useState(0);
  /** The menu is only offered while the textbox has focus. */
  const [focused, setFocused] = useState(false);
  /** Where the `@` is whose menu Esc closed; that menu stays closed. */
  const [dismissedAt, setDismissedAt] = useState<number>();
  /** The caret to restore after the next render, once React has written the new text. */
  const pendingCaret = useRef<number>();

  const wordAgents = useMemo(() => (agents ?? []).filter((a) => a.hosts.includes("word")), [agents]);
  const mention = mentionAt(text, caret);
  const options =
    !focused || mention === undefined || mention.start === dismissedAt
      ? []
      : wordAgents.filter((a) => matches(a, mention.query));
  const menuOpen = options.length > 0;
  const activeIndex = Math.min(highlight, options.length - 1);
  const activeOption = menuOpen ? options[activeIndex] : undefined;

  useLayoutEffect(() => {
    const el = textarea.current;
    if (el === null) return;
    el.style.height = "auto";
    el.style.height = `${Math.max(MIN_HEIGHT_PX, Math.min(el.scrollHeight, MAX_HEIGHT_PX))}px`;
  }, [text]);

  useLayoutEffect(() => {
    const at = pendingCaret.current;
    if (at === undefined) return;
    pendingCaret.current = undefined;
    textarea.current?.setSelectionRange(at, at);
  });

  // Esc stops the active run from anywhere in the pane, unless something (the menu, an IME) handled it.
  useEffect(() => {
    if (!active) return;
    const onKeyDown = (event: globalThis.KeyboardEvent) => {
      if (event.key === "Escape" && !event.defaultPrevented && !isImeKey(event)) onStop();
    };
    window.addEventListener("keydown", onKeyDown);
    return () => window.removeEventListener("keydown", onKeyDown);
  }, [active, onStop]);

  const replaceText = (next: string, at: number) => {
    setText(next);
    setCaret(at);
    pendingCaret.current = at;
  };

  useImperativeHandle(
    ref,
    () => ({
      fill(next) {
        replaceText(next, next.length);
        setDismissedAt(undefined);
        textarea.current?.focus();
      },
      focus() {
        textarea.current?.focus();
      },
    }),
    [],
  );

  const pick = (picked: AgentInfo) => {
    if (mention === undefined) return;
    const rest = text.slice(0, mention.start) + text.slice(caret);
    setAgent(picked);
    setDismissedAt(undefined);
    if (rest.trim() === "") replaceText(picked.starterPrompt, picked.starterPrompt.length);
    else replaceText(rest, mention.start);
    textarea.current?.focus();
  };

  const send = () => {
    const prompt = text.trim();
    if (prompt === "" || active || !canSend) return;
    onSend(agent === undefined ? { prompt } : { prompt, agent });
    replaceText("", 0);
    setAgent(undefined);
    setDismissedAt(undefined);
  };

  const onChange = (event: ChangeEvent<HTMLTextAreaElement>) => {
    const { value, selectionStart } = event.target;
    setText(value);
    setCaret(selectionStart);
    setHighlight(0);
    if (mentionAt(value, selectionStart)?.start !== dismissedAt) setDismissedAt(undefined);
  };

  const onKeyDown = (event: KeyboardEvent<HTMLTextAreaElement>) => {
    if (isImeKey(event.nativeEvent)) return;
    if (mention !== undefined && activeOption !== undefined) {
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
          setDismissedAt(mention.start);
          return;
      }
    }
    if (event.key === "Backspace" && text === "" && agent !== undefined) {
      event.preventDefault();
      setAgent(undefined);
      return;
    }
    if (event.key === "Enter" && !event.shiftKey) {
      event.preventDefault();
      send();
    }
  };

  return (
    <div className={styles.root}>
      {menuOpen && (
        <AgentMenu
          id={menuId}
          agents={options}
          activeIndex={activeIndex}
          onPick={pick}
          onActivate={setHighlight}
        />
      )}
      <div className={styles.box}>
        {agent !== undefined && (
          <div className={styles.chips}>
            <AgentChip name={agent.name} onRemove={() => setAgent(undefined)} />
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
          aria-controls={menuOpen ? menuId : undefined}
          aria-activedescendant={activeOption === undefined ? undefined : agentOptionId(menuId, activeOption)}
          onChange={onChange}
          onSelect={(event) => setCaret(event.currentTarget.selectionStart)}
          onFocus={() => setFocused(true)}
          onBlur={() => setFocused(false)}
          onKeyDown={onKeyDown}
        />
        <div className={styles.toolbar}>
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
