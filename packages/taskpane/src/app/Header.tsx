import { Caption1, Dropdown, makeStyles, Option, Title3, tokens } from "@fluentui/react-components";
import type { Capabilities } from "@counsel/office-gateway";
import type { ProviderId } from "@counsel/shared";
import { useEffect, useState } from "react";
import type { ApiClient } from "../api/apiClient";
import { t } from "../strings/t";

const useStyles = makeStyles({
  root: {
    display: "flex",
    alignItems: "center",
    justifyContent: "space-between",
    gap: tokens.spacingHorizontalS,
  },
  title: { display: "flex", flexDirection: "column" },
  providers: { minWidth: "unset", maxWidth: "50%" },
});

type ProviderList = { ids: ProviderId[]; preferred?: ProviderId };

/** The available providers; none when the agent can't list them. */
function useAvailableProviders(api: Pick<ApiClient, "getProviders">): ProviderList {
  const [list, setList] = useState<ProviderList>({ ids: [] });
  useEffect(() => {
    let mounted = true;
    api.getProviders().then(
      (res) => {
        const ids = res.providers.filter((p) => p.available).map((p) => p.id);
        if (mounted) setList({ ids, preferred: ids.includes(res.default) ? res.default : ids[0] });
      },
      () => undefined,
    );
    return () => {
      mounted = false;
    };
  }, [api]);
  return list;
}

export type HeaderProps = {
  caps: Capabilities;
  api: Pick<ApiClient, "getProviders">;
};

/** The provider choice is display-only for now: runs don't send it yet. */
export function Header({ caps, api }: HeaderProps) {
  const styles = useStyles();
  const { ids, preferred } = useAvailableProviders(api);
  const [chosen, setChosen] = useState<string>();
  const current = chosen ?? preferred;

  return (
    <header className={styles.root}>
      <div className={styles.title}>
        <Title3 as="h1">{t("app.title")}</Title3>
        <Caption1>{`${t(`host.${caps.host}`)} · ${caps.platform}`}</Caption1>
      </div>
      {ids.length > 0 && (
        <Dropdown
          className={styles.providers}
          size="small"
          aria-label={t("header.provider")}
          value={current === undefined ? "" : t(`provider.${current}`)}
          selectedOptions={current === undefined ? [] : [current]}
          onOptionSelect={(_, data) => setChosen(data.optionValue)}
        >
          {ids.map((id) => (
            <Option key={id} value={id}>
              {t(`provider.${id}`)}
            </Option>
          ))}
        </Dropdown>
      )}
    </header>
  );
}
