import {
  makeStyles,
  Menu,
  MenuButton,
  MenuItemRadio,
  MenuList,
  MenuPopover,
  MenuTrigger,
  MessageBar,
  MessageBarBody,
  tokens,
  type MenuProps,
} from "@fluentui/react-components";
import { BriefcaseRegular } from "@fluentui/react-icons";
import type { Matter } from "@counsel/shared";
import { t } from "../strings/t";

/** The menu's radio group, and the value of its "No matter" item (a matter's id is never empty). */
const GROUP = "matter";
const NO_MATTER = "";

// The picker sits in the pane header's grid: the button in the middle of its row, the notice across the row below.
const useStyles = makeStyles({
  button: {
    justifySelf: "center",
    minWidth: 0,
    maxWidth: "100%",
    fontSize: "13px",
    fontWeight: tokens.fontWeightSemibold,
  },
  name: { minWidth: 0, overflow: "hidden", textOverflow: "ellipsis", whiteSpace: "nowrap" },
  notice: { gridColumn: "1 / -1" },
});

export type MatterPickerProps = {
  /** The Library's matters; undefined while they load. */
  matters: readonly Matter[] | undefined;
  /** The document's matter; undefined for none. */
  matterId: string | undefined;
  /** The last choice couldn't be saved in the document. */
  saveFailed: boolean;
  /** The lawyer chose another matter (undefined for none). */
  onSelect: (id: string | undefined) => void;
};

/**
 * The header's matter: a button named after it that opens a menu of "No matter" and the Library's matters, the current
 * one checked. When the choice couldn't be saved in the document, a warning under the header says it applies until
 * the document closes.
 */
export function MatterPicker({ matters = [], matterId, saveFailed, onSelect }: MatterPickerProps) {
  const styles = useStyles();
  const name = matters.find((matter) => matter.id === matterId)?.name ?? t("matter.none");
  const choose: MenuProps["onCheckedValueChange"] = (_, { checkedItems }) => {
    const value = checkedItems[0];
    const id = value === undefined || value === NO_MATTER ? undefined : value;
    if (id !== matterId) onSelect(id);
  };
  return (
    <>
      <Menu checkedValues={{ [GROUP]: [matterId ?? NO_MATTER] }} onCheckedValueChange={choose}>
        <MenuTrigger disableButtonEnhancement>
          <MenuButton
            className={styles.button}
            appearance="subtle"
            icon={<BriefcaseRegular />}
            aria-label={t("matter.button", { name })}
          >
            <span className={styles.name}>{name}</span>
          </MenuButton>
        </MenuTrigger>
        <MenuPopover>
          <MenuList>
            <MenuItemRadio name={GROUP} value={NO_MATTER}>
              {t("matter.none")}
            </MenuItemRadio>
            {matters.map((matter) => (
              <MenuItemRadio key={matter.id} name={GROUP} value={matter.id}>
                {matter.name}
              </MenuItemRadio>
            ))}
          </MenuList>
        </MenuPopover>
      </Menu>
      {saveFailed && (
        <MessageBar className={styles.notice} intent="warning" layout="multiline">
          <MessageBarBody>{t("matter.saveFailed")}</MessageBarBody>
        </MessageBar>
      )}
    </>
  );
}
