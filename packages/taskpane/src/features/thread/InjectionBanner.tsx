import { MessageBar, MessageBarBody } from "@fluentui/react-components";
import { useId } from "react";
import { t } from "../../strings/t";
import type { RunWarning } from "../../thread/threadStore";

/** The detail of a run's warning about text that looks like instructions to an AI, if it has one. */
export function injectionDetail(warnings: readonly RunWarning[]): string | undefined {
  return warnings.find((warning) => warning.code === "injection_suspected")?.detail;
}

/** The number of places a warning's `detail` names, when it is a positive whole number. */
function placesOf(detail: string): number | undefined {
  if (!/^[1-9]\d*$/.test(detail)) return undefined;
  const places = Number(detail);
  return Number.isSafeInteger(places) ? places : undefined;
}

/**
 * Says the run's document or sources held text that looks like instructions to an AI, in `detail` places (or "some
 * places" when the count isn't one), and that Counsel ignores it.
 */
export function injectionMessage(detail: string): string {
  const places = placesOf(detail);
  return places === undefined ? t("run.injectionSuspected") : t("run.injectionSuspected", { n: places });
}

export type InjectionBannerProps = {
  /** The warning's detail: how many places looked like instructions. */
  detail: string;
};

/**
 * The run's `injectionMessage`. It stays with the run: nothing dismisses it. It says nothing itself: the thread's live
 * region does, for a run under way.
 */
export function InjectionBanner({ detail }: InjectionBannerProps) {
  const messageId = useId();
  return (
    <MessageBar intent="warning" layout="multiline" aria-labelledby={messageId} data-testid="injection-banner">
      <MessageBarBody id={messageId}>{injectionMessage(detail)}</MessageBarBody>
    </MessageBar>
  );
}
