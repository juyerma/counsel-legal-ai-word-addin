import { Button, MessageBar, MessageBarActions, MessageBarBody } from "@fluentui/react-components";
import type { RefObject } from "react";
import { t } from "../../strings/t";

export type LoadFailedNoticeProps = {
  /** What couldn't be loaded. */
  message: string;
  retryButton: RefObject<HTMLButtonElement>;
  /** Retry's load is under way: Retry stays focusable but does nothing. */
  retrying: boolean;
  onRetry: () => void;
};

/** A load failed: it says so, with Retry. */
export function LoadFailedNotice({ message, retryButton, retrying, onRetry }: LoadFailedNoticeProps) {
  return (
    <MessageBar intent="error" layout="multiline">
      <MessageBarBody>{message}</MessageBarBody>
      <MessageBarActions>
        <Button ref={retryButton} disabledFocusable={retrying} onClick={onRetry}>
          {t("boot.retry")}
        </Button>
      </MessageBarActions>
    </MessageBar>
  );
}
