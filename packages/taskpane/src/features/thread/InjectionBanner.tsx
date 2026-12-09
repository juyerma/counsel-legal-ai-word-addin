import { MessageBar, MessageBarBody } from "@fluentui/react-components";
import { t } from "../../strings/t";

/** The number of places a warning's `detail` names, when it is a positive whole number. */
function placesOf(detail: string): number | undefined {
  if (!/^[1-9]\d*$/.test(detail)) return undefined;
  const places = Number(detail);
  return Number.isSafeInteger(places) ? places : undefined;
}

export type InjectionBannerProps = {
  /** The warning's detail: how many places looked like instructions. */
  detail: string;
};

/**
 * Says the run's document or sources held text that looks like instructions to an AI, and in how many places (or
 * "some places" when the count isn't one), and that Counsel ignores it. It stays with the run: nothing dismisses it.
 */
export function InjectionBanner({ detail }: InjectionBannerProps) {
  const places = placesOf(detail);
  return (
    <MessageBar intent="warning" layout="multiline" politeness="polite" data-testid="injection-banner">
      <MessageBarBody>
        {places === undefined ? t("run.injectionSuspected") : t("run.injectionSuspected", { n: places })}
      </MessageBarBody>
    </MessageBar>
  );
}
