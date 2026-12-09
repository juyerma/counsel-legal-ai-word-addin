import {
  Button,
  Dropdown,
  Field,
  makeStyles,
  Option,
  Radio,
  RadioGroup,
  tokens,
  Tooltip,
  type DropdownProps,
  type RadioGroupProps,
} from "@fluentui/react-components";
import { ArrowLeft20Regular } from "@fluentui/react-icons";
import type { ProviderInfo } from "@counsel/shared";
import { useCallback, useEffect, useId, useRef, useState, type KeyboardEvent } from "react";
import { useStore, type StoreApi } from "zustand";
import type { ApiClient } from "../../api/apiClient";
import type { RunnerProvider, SettingsState } from "../../settings/settingsStore";
import { t } from "../../strings/t";
import { GitHubSignIn, type GitHubSignInProps } from "./GitHubSignIn";

const useStyles = makeStyles({
  // The panel scrolls edge to edge, so its scrollbar sits at the pane's edge.
  root: {
    display: "flex",
    flexDirection: "column",
    gap: "16px",
    flexGrow: 1,
    minHeight: 0,
    margin: "0 -12px",
    padding: "0 12px 12px",
    overflowY: "auto",
  },
  // Back's icon lines up with the fields' labels.
  header: { display: "flex", alignItems: "center", gap: "4px", marginLeft: "-6px" },
  back: { flexShrink: 0, minWidth: "32px", width: "32px", height: "32px" },
  title: {
    margin: 0,
    fontFamily: "var(--c-serif)",
    fontSize: "22px",
    fontWeight: tokens.fontWeightRegular,
    lineHeight: "28px",
    color: "var(--c-ink)",
    // Focus lands here when Settings opens, for screen readers; it isn't a control.
    outlineStyle: "none",
  },
  runner: { display: "flex", flexDirection: "column", gap: "2px" },
  // Under the Copilot radio, in line with its label.
  copilotAccount: { display: "flex", flexDirection: "column", gap: "8px", paddingLeft: "32px" },
  notice: { margin: 0, color: "var(--c-muted)", fontSize: "13px", lineHeight: "20px" },
  model: { minWidth: 0 },
});

/** The model list's value for Copilot's default, which sends no model (a model's id is never empty). */
const DEFAULT_MODEL = "";

const isRunnerProvider = (value: string): value is RunnerProvider => value === "mock" || value === "copilot";

type CopilotAccountProps = GitHubSignInProps & {
  /** Copilot as the service lists it; undefined until the runners load, or when they couldn't. */
  copilot: ProviderInfo | undefined;
  /** The id of the line that describes the Copilot radio. */
  noticeId: string;
};

/**
 * Copilot's account on this machine, under its runner while it is chosen: while Copilot isn't signed in, a line that
 * says so; and the service's GitHub sign-in.
 */
function CopilotAccount({ copilot, noticeId, api, shown, onAccountChanged }: CopilotAccountProps) {
  const styles = useStyles();
  return (
    <div className={styles.copilotAccount}>
      {copilot?.available === false && (
        <p id={noticeId} className={styles.notice}>
          {t("settings.copilotSignedOut")}
        </p>
      )}
      <GitHubSignIn api={api} shown={shown} onAccountChanged={onAccountChanged} />
    </div>
  );
}

export type SettingsPanelProps = {
  api: Pick<ApiClient, "getProviders"> & GitHubSignInProps["api"];
  settings: StoreApi<SettingsState>;
  /** It is on screen: false while another tab shows, though it stays open. */
  shown: boolean;
  onClose: () => void;
};

/**
 * The runner each run asks for: the mock or GitHub Copilot, and for Copilot its model. The runners are loaded each
 * time Settings opens, and again once the service signs in to GitHub or out from here; until they load, and when they
 * can't, the runner can still be chosen, without a model list. Copilot can be chosen signed out, and then says it needs
 * a sign-in, and offers one. A choice applies to the runs sent after it, so a run under way keeps its runner. Back, or
 * Esc, closes it; Esc goes no further, so it never also stops a run. Focus moves to the title when it opens.
 */
export function SettingsPanel({ api, settings, shown, onClose }: SettingsPanelProps) {
  const styles = useStyles();
  const titleId = useId();
  const noticeId = useId();
  const title = useRef<HTMLHeadingElement>(null);
  const runner = useStore(settings, (state) => state.runner);
  const [copilot, setCopilot] = useState<ProviderInfo>();
  /** Each load of the runners after the first. */
  const [reloads, setReloads] = useState(0);
  const reloadRunners = useCallback(() => setReloads((n) => n + 1), []);

  useEffect(() => {
    title.current?.focus();
  }, []);

  useEffect(() => {
    let open = true;
    api.getProviders().then(
      ({ providers }) => {
        if (!open) return;
        const listed = providers.find((provider) => provider.id === "copilot");
        const found: ProviderInfo = listed ?? { id: "copilot", available: false, models: [] };
        settings.getState().modelsListed(found.models);
        setCopilot(found);
      },
      () => {
        // The runner choice stays usable; the model list stays hidden.
      },
    );
    return () => {
      open = false;
    };
  }, [api, settings, reloads]);

  const chooseRunner: RadioGroupProps["onChange"] = (_, { value }) => {
    if (isRunnerProvider(value)) settings.getState().setProvider(value);
  };
  const chooseModel: DropdownProps["onOptionSelect"] = (_, { optionValue }) => {
    if (optionValue === undefined) return;
    settings.getState().setModel(optionValue === DEFAULT_MODEL ? undefined : optionValue);
  };

  const closeOnEscape = (event: KeyboardEvent) => {
    if (event.key !== "Escape" || event.defaultPrevented) return;
    // Handled here, so the composer's Esc never also stops a run.
    event.preventDefault();
    onClose();
  };

  const copilotChosen = runner.provider === "copilot";
  const signedOut = copilot?.available === false;
  const listedModels = copilot?.models ?? [];
  const chosenModel = runner.model;
  // A model kept while the service lists none is shown by its id, so the list shows what runs send.
  const models =
    chosenModel === undefined || listedModels.some((listed) => listed.id === chosenModel)
      ? listedModels
      : [...listedModels, { id: chosenModel, name: chosenModel }];
  const model = models.find((listed) => listed.id === chosenModel);
  return (
    <section className={styles.root} aria-labelledby={titleId} onKeyDown={closeOnEscape}>
      <div className={styles.header}>
        <Tooltip content={t("settings.back")} relationship="label">
          <Button className={styles.back} appearance="subtle" icon={<ArrowLeft20Regular />} onClick={onClose} />
        </Tooltip>
        <h2 ref={title} id={titleId} className={styles.title} tabIndex={-1}>
          {t("settings.title")}
        </h2>
      </div>
      <div className={styles.runner}>
        <Field label={t("settings.runner")}>
          <RadioGroup value={runner.provider} onChange={chooseRunner}>
            <Radio value="mock" label={t("settings.runner.mock")} />
            <Radio
              value="copilot"
              label={t("settings.runner.copilot")}
              aria-describedby={copilotChosen && signedOut ? noticeId : undefined}
            />
          </RadioGroup>
        </Field>
        {copilotChosen && (
          <CopilotAccount
            copilot={copilot}
            noticeId={noticeId}
            api={api}
            shown={shown}
            onAccountChanged={reloadRunners}
          />
        )}
      </div>
      {copilotChosen && copilot !== undefined && (
        <Field label={t("settings.model")}>
          <Dropdown
            className={styles.model}
            value={model?.name ?? t("settings.model.default")}
            selectedOptions={[model?.id ?? DEFAULT_MODEL]}
            onOptionSelect={chooseModel}
          >
            <Option value={DEFAULT_MODEL}>{t("settings.model.default")}</Option>
            {models.map((listed) => (
              <Option key={listed.id} value={listed.id}>
                {listed.name}
              </Option>
            ))}
          </Dropdown>
        </Field>
      )}
    </section>
  );
}
