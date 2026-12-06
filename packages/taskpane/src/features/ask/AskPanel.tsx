import { Button, makeStyles, MessageBar, MessageBarBody, Text, Textarea, tokens } from "@fluentui/react-components";
import type { WordDocumentPort } from "@counsel/office-gateway";
import { useEffect, useState, type KeyboardEvent } from "react";
import { useStore, type StoreApi } from "zustand";
import type { RunError, RunStatus, ThreadRun, ThreadState } from "../../thread/threadStore";
import { t } from "../../strings/t";
import { AnswerView } from "./AnswerView";
import { StepsTimeline } from "./StepsTimeline";

const useStyles = makeStyles({
  root: { display: "flex", flexDirection: "column", gap: tokens.spacingVerticalM },
  actions: { display: "flex", gap: tokens.spacingHorizontalS },
});

/** What the live region says: `ask.ready` once a run completes, so it is announced once per run. */
function statusKey(status: RunStatus): string | undefined {
  if (status === "completed") return "ask.ready";
  if (status === "cancelled") return "run.cancelled";
  return undefined;
}

/**
 * The key belongs to an IME composition. WebKit (Word on Mac, Safari) fires compositionend before the keydown that
 * commits or cancels it, so that keydown has `isComposing` false and only `keyCode` 229 gives it away.
 */
const isImeKey = (event: globalThis.KeyboardEvent) => event.isComposing || event.keyCode === 229;

/** Esc stops the active run from anywhere in the pane. */
function useEscapeToCancel(store: StoreApi<ThreadState>, active: boolean) {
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
  store: StoreApi<ThreadState>;
  doc: Pick<WordDocumentPort, "selectCitation">;
};

const NO_STEPS: ThreadRun["steps"] = [];
const NO_CITATIONS: ThreadRun["citations"] = [];
const NO_ORDINALS: ThreadRun["ordinals"] = {};

/** Asks about the document and shows the thread's last run. */
export function AskPanel({ store, doc }: AskPanelProps) {
  const styles = useStyles();
  const run = useStore(store, (s) => s.runs.at(-1));
  const active = useStore(store, (s) => s.active);
  const status: RunStatus = run?.status ?? "idle";
  const [prompt, setPrompt] = useState("");
  useEscapeToCancel(store, active);

  // The whole document goes with every run, and a selection travels in the snapshot: there is no scope to choose.
  const submit = () => {
    const text = prompt.trim();
    if (text === "" || store.getState().active) return;
    void store.getState().send({ prompt: text });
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
      <div className={styles.actions}>
        <Button appearance="primary" disabled={active || prompt.trim() === ""} onClick={submit}>
          {t("ask.submit")}
        </Button>
        {active && <Button onClick={() => void store.getState().cancel()}>{t("ask.cancel")}</Button>}
      </div>
      {run?.error !== undefined && <RunErrorBar error={run.error} />}
      <Text role="status" aria-live="polite">
        {announcement === undefined ? "" : t(announcement)}
      </Text>
      <StepsTimeline steps={run?.steps ?? NO_STEPS} />
      <AnswerView
        answer={run?.answer ?? ""}
        citations={run?.citations ?? NO_CITATIONS}
        ordinals={run?.ordinals ?? NO_ORDINALS}
        streaming={status === "streaming"}
        doc={doc}
      />
    </div>
  );
}
