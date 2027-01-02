import * as React from "react";
import { Button, Switch, Text } from "@fluentui/react-components";
import { BugRegular, QuestionCircleRegular } from "@fluentui/react-icons";
import { useStyles } from "./styles";

export type ScriptTypeCategory = "DQL" | "T-SQL" | "PL/SQL" | "Code";
export type ScriptTypeSettings = Record<ScriptTypeCategory, boolean>;

export const scriptTypeCategories: ScriptTypeCategory[] = ["DQL", "T-SQL", "PL/SQL", "Code"];
export const defaultScriptTypeSettings: ScriptTypeSettings = {
  DQL: false,
  "T-SQL": true,
  "PL/SQL": false,
  Code: true,
};

export function HelpSettingsSection({
  metadata,
  scriptTypeSettings,
  onSettingChange,
}: {
  metadata: { name: string; version: string; releaseDate: string };
  scriptTypeSettings: ScriptTypeSettings;
  onSettingChange: (category: ScriptTypeCategory, enabled: boolean) => void;
}): React.JSX.Element {
  const styles = useStyles();

  return (
    <section className={styles.helpSection} aria-label="Help and settings">
      <div className={styles.helpInformation}>
        <img className={styles.helpLogo} src="assets/logo-filled.png" alt="Script Tools logo" />
        <div className={styles.appMetadata} aria-label="Add-in information">
          <Text className={styles.metadataLabel}>Add-in</Text>
          <Text className={styles.metadataValue}>{metadata.name}</Text>
          <Text className={styles.metadataLabel}>Version</Text>
          <Text className={styles.metadataValue}>{metadata.version}</Text>
          <Text className={styles.metadataLabel}>Release Date</Text>
          <Text className={styles.metadataValue}>{metadata.releaseDate}</Text>
        </div>
      </div>
      <div>
        <Text className={styles.copyright} size={200}>
          © {new Date().getFullYear()} Anthony Duguid. All rights reserved.
        </Text>
        <div className={styles.helpActions}>
          <Button
            as="a"
            className={styles.helpAction}
            icon={<QuestionCircleRegular aria-hidden="true" />}
            href="https://github.com/Excel-projects/Script-Help/blob/master/README.md"
            target="_blank"
            rel="noreferrer"
            appearance="secondary"
          >
            How To
          </Button>
          <Button
            as="a"
            className={styles.helpAction}
            icon={<BugRegular aria-hidden="true" />}
            href="https://github.com/Excel-projects/Script-Help/issues/new"
            target="_blank"
            rel="noreferrer"
            appearance="secondary"
          >
            Report Issue
          </Button>
        </div>
      </div>
      <section className={styles.settingsSection} aria-label="Settings">
        <Text as="h2" size={500} weight="semibold">
          Settings
        </Text>
        <Text className={styles.settingsDescription}>
          Choose which script types appear in the Script tab.
        </Text>
        <div className={styles.settingsRows}>
          {scriptTypeCategories.map((category, index) => (
            <div
              className={`${styles.settingsRow} ${index === scriptTypeCategories.length - 1 ? styles.settingsRowLast : ""}`}
              key={category}
            >
              <Text>{category === "Code" ? "Markup" : category}</Text>
              <Switch
                className={styles.settingsSwitch}
                aria-label={`${category === "Code" ? "Markup" : category} script types`}
                checked={scriptTypeSettings[category]}
                onChange={(_, data) => onSettingChange(category, data.checked)}
              />
            </div>
          ))}
        </div>
      </section>
    </section>
  );
}
