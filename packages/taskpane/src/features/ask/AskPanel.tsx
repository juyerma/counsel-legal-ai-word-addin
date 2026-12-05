import {
  Button,
  makeStyles,
  MessageBar,
  MessageBarBody,
  Radio,
  RadioGroup,
  Text,
  Textarea,
  tokens,
} from "@fluentui/react-components";
import type { WordDocumentPort } from "@counsel/office-gateway";
import { useEffect, useRef, useState, type KeyboardEvent } from "react";
import { useStore } from "zustand";
import type { RunError, RunStatus, RunStore } from "../../run/runStore";
import type { ServedTextRegister } from "../../run/servedTexts";
import { t } from "../../strings/t";
import { AnswerView } from "./AnswerView";
import { StepsTimeline } from "./StepsTimeline";

const useStyles = makeStyles({
  root: { display: "flex", flexDirection: "column", gap: tokens.spacingVerticalM },
  actions: { display: "flex", gap: tokens.spacingHorizontalS },
});

type Scope = "document" | "selection";

const isActive = (status: RunStatus) => status === "starting" || status === "streaming";

/** What the live region says: `ask.ready` once a run completes, so it is announced once per run. */
function statusKey(status: RunStatus): string | undefined {
  if (status === "completed") return "ask.ready";
  if (status === "cancelled") return "run.cancelled";
  return undefined;
}

/**
 * Whole document, or Selection when text was selected at mount and the user hasn't chosen yet. Word always reports
 * the caret's paragraph, so only selected text counts.
 */
function useScope(doc: Pick<WordDocumentPort, "getSelection">) {
  const [scope, setScope] = useState<Scope>("document");
  const chosen = useRef(false);
  useEffect(() => {
    let mounted = true;
    doc.getSelection().then(
      ({ text }) => {
        if (mounted && !chosen.current && text.trim() !== "") setScope("selection");
      },
      () => undefined,
    );
    return () => {
      mounted = false;
    };
  }, [doc]);
  const choose = (next: Scope) => {
    chosen.current = true;
    setScope(next);
  };
  return [scope, choose] as const;
}

/**
 * The key belongs to an IME composition. WebKit (Word on Mac, Safari) fires compositionend before the keydown that
 * commits or cancels it, so that keydown has `isComposing` false and only `keyCode` 229 gives it away.
 */
const isImeKey = (event: globalThis.KeyboardEvent) => event.isComposing || event.keyCode === 229;

/** Esc stops the active run from anywhere in the pane. */
function useEscapeToCancel(store: RunStore, active: boolean) {
  useEffect(() => {
    if (!active) return;
    const onKeyDown = (event: globalThis.KeyboardEvent) => {
      if (event.key === "Escape" && !event.defaultPrevented && !isImeKey(event)) void store.getState().cancel();
    };
    window.addEventListener("keydown", onKeyDown);
    return () => window.removeEventListener("keydown", onKeyDown);
  }, [store, active]);
}

function RunErrorBar({ error }: { error: RunError }) {
  return (
    <MessageBar intent="error" layout="multiline">
      <MessageBarBody>
        <div>{t(error.key)}</div>
        {error.correlationId !== undefined && <div>{`${t("run.reference")} ${error.correlationId}`}</div>}
      </MessageBarBody>
    </MessageBar>
  );
}

export type AskPanelProps = {
  store: RunStore;
  served: ServedTextRegister;
  doc: Pick<WordDocumentPort, "getSelection" | "selectCitation">;
};

export function AskPanel({ store, served, doc }: AskPanelProps) {
  const styles = useStyles();
  const status = useStore(store, (s) => s.status);
  const runId = useStore(store, (s) => s.runId);
  const steps = useStore(store, (s) => s.steps);
  const answer = useStore(store, (s) => s.answer);
  const citations = useStore(store, (s) => s.citations);
  const error = useStore(store, (s) => s.error);
  const [prompt, setPrompt] = useState("");
  const [scope, setScope] = useScope(doc);
  const active = isActive(status);
  useEscapeToCancel(store, active);

  const submit = () => {
    const instruction = prompt.trim();
    if (instruction === "" || isActive(store.getState().status)) return;
    void store.getState().startAsk(instruction, scope);
  };

  const onPromptKeyDown = (event: KeyboardEvent<HTMLTextAreaElement>) => {
    if (event.key !== "Enter" || event.shiftKey || isImeKey(event.nativeEvent)) return;
    event.preventDefault();
    submit();
  };

  const announcement = statusKey(status);
  return (
    <div className={styles.root}>
      <Textarea
        value={prompt}
        onChange={(_, data) => setPrompt(data.value)}
        onKeyDown={onPromptKeyDown}
        placeholder={t("ask.placeholder")}
        aria-label={t("ask.placeholder")}
        resize="vertical"
      />
      <RadioGroup
        layout="horizontal"
        value={scope}
        onChange={(_, data) => setScope(data.value === "selection" ? "selection" : "document")}
        aria-label={t("ask.scope")}
      >
        <Radio value="document" label={t("ask.scope.document")} />
        <Radio value="selection" label={t("ask.scope.selection")} />
      </RadioGroup>
      <div className={styles.actions}>
        <Button appearance="primary" disabled={active || prompt.trim() === ""} onClick={submit}>
          {t("ask.submit")}
        </Button>
        {active && <Button onClick={() => void store.getState().cancel()}>{t("ask.cancel")}</Button>}
      </div>
      {error !== undefined && <RunErrorBar error={error} />}
      <Text role="status" aria-live="polite">
        {announcement === undefined ? "" : t(announcement)}
      </Text>
      <StepsTimeline steps={steps} />
      <AnswerView
        runId={runId}
        answer={answer}
        citations={citations}
        streaming={status === "streaming"}
        served={served}
        doc={doc}
      />
    </div>
  );
}
