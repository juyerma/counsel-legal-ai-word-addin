import { Tooltip } from "@fluentui/react-components";
import { useState, type ReactElement } from "react";

export type DisabledReasonProps = {
  /** The control can't be used: it is described by `reason`, in a tooltip on hover and focus. */
  disabled: boolean;
  reason: string;
  /** The control: `disabledFocusable` while disabled, so the reason stays reachable. */
  children: ReactElement;
};

/** Says why a control is unavailable while it is; nothing otherwise. */
export function DisabledReason({ disabled, reason, children }: DisabledReasonProps) {
  const [visible, setVisible] = useState(false);
  // A pointer or focus that arrived while the control could be used doesn't show the reason once it can't.
  const [wasDisabled, setWasDisabled] = useState(disabled);
  if (disabled !== wasDisabled) {
    setWasDisabled(disabled);
    setVisible(false);
  }
  return (
    <Tooltip
      content={reason}
      relationship={disabled ? "description" : "inaccessible"}
      visible={disabled && visible}
      onVisibleChange={(_, data) => setVisible(disabled && data.visible)}
    >
      {children}
    </Tooltip>
  );
}
