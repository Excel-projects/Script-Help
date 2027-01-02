import * as React from "react";
import { MessageBar, MessageBarBody, Text } from "@fluentui/react-components";
import {
  activateWorksheet,
  cleanTableData,
  clearTableInteriorColor,
  formatSelectedTableColumn,
  listWorksheets,
  replaceTableBlanks,
  separateTableValues,
  setWorksheetVisibility,
  sortWorksheetsAscending,
  sortWorksheetsDescending,
  generateSelectedTableScript,
  type WorksheetInfo,
} from "../taskpane";
import { isValidTableAlias, type ScriptOption } from "../scriptGenerators";
import {
  HelpSettingsSection,
  type ScriptTypeCategory,
  type ScriptTypeSettings,
  defaultScriptTypeSettings,
  scriptTypeCategories,
} from "./HelpSettingsSection";
import { ManageSection } from "./ManageSection";
import { Navigation, type View } from "./Navigation";
import { ScriptSection } from "./ScriptSection";
import { TransformSection } from "./TransformSection";
import { useStyles } from "./styles";

declare const __APP_METADATA__: {
  name: string;
  version: string;
  releaseDate: string;
};

const applicationMetadata =
  typeof __APP_METADATA__ === "undefined"
    ? { name: "Script Tools", version: "1.0.0.0", releaseDate: "07-Dec-2026" }
    : __APP_METADATA__;

const scriptTypeStorageKey = "scriptTools.scriptTypeSettings";

const formulaOptions: Array<{ label: string; value: ScriptOption }> = [
  { label: "DQL Append", value: "dql-append" },
  { label: "DQL Append/Locked", value: "dql-append-locked" },
  { label: "DQL Create", value: "dql-create" },
  { label: "DQL Truncate/Append", value: "dql-truncate-append" },
  { label: "DQL Update", value: "dql-update" },
  { label: "DQL Update/Locked", value: "dql-update-locked" },
  { label: "T-SQL Create Table", value: "tsql-create-table" },
  { label: "T-SQL Insert Values", value: "tsql-insert-values" },
  { label: "T-SQL Merge Values", value: "tsql-merge-values" },
  { label: "T-SQL Select Values", value: "tsql-select-values" },
  { label: "T-SQL Select Union", value: "tsql-select-union" },
  { label: "T-SQL Update Values", value: "tsql-update-values" },
  { label: "PL/SQL Create Table", value: "plsql-create-table" },
  { label: "PL/SQL Insert Values", value: "plsql-insert-values" },
  { label: "PL/SQL Merge Values", value: "plsql-merge-values" },
  { label: "PL/SQL Select Values", value: "plsql-select-values" },
  { label: "PL/SQL Select Union", value: "plsql-select-union" },
  { label: "PL/SQL Update Values", value: "plsql-update-values" },
  { label: "Markdown Table", value: "markdown-table" },
  { label: "HTML Table", value: "html-table" },
  { label: "XML Values", value: "xml-values" },
  { label: "DAX Data Table", value: "dax-data-table" },
];

export default function App(): React.JSX.Element {
  const styles = useStyles();
  const [view, setView] = React.useState<View>("data");
  const [worksheets, setWorksheets] = React.useState<WorksheetInfo[]>([]);
  const [loading, setLoading] = React.useState(true);
  const [busy, setBusy] = React.useState(false);
  const [error, setError] = React.useState<string | null>(null);
  const [notice, setNotice] = React.useState<string | null>(null);
  const [replacement, setReplacement] = React.useState("NULL");
  const [delimiter, setDelimiter] = React.useState(";");
  const [dateFormat, setDateFormat] = React.useState("dd-mmm-yyyy");
  const [timeFormat, setTimeFormat] = React.useState("h:mm:ss AM/PM");
  const [generatedScript, setGeneratedScript] = React.useState("");
  const [generatedScriptOption, setGeneratedScriptOption] = React.useState<
    ScriptOption | undefined
  >();
  const [tableAlias, setTableAlias] = React.useState("tbl");
  const [selectedFormula, setSelectedFormula] = React.useState<ScriptOption | undefined>();
  const [scriptTypeSettings, setScriptTypeSettings] =
    React.useState<ScriptTypeSettings>(defaultScriptTypeSettings);
  const working = loading || busy;
  const hasHiddenWorksheets = worksheets.some((worksheet) => worksheet.visibility !== "Visible");

  const refresh = React.useCallback(async () => {
    setLoading(true);
    setError(null);
    setNotice(null);
    try {
      const items = await listWorksheets();
      setWorksheets(items.sort((left, right) => left.position - right.position));
    } catch (caught) {
      setError(caught instanceof Error ? caught.message : "Unable to read worksheets.");
    } finally {
      setLoading(false);
    }
  }, []);

  React.useEffect(() => {
    void refresh();
  }, [refresh]);

  React.useEffect(() => {
    try {
      const savedSettings = window.localStorage.getItem(scriptTypeStorageKey);
      if (savedSettings === null) return;

      const parsed: unknown = JSON.parse(savedSettings);
      if (!isScriptTypeSettings(parsed)) {
        throw new Error("Saved script type settings have an invalid format.");
      }
      setScriptTypeSettings(parsed);
    } catch (caught) {
      setError(caught instanceof Error ? caught.message : "Unable to load script type settings.");
    }
  }, []);

  const runWorksheetAction = async (action: () => Promise<void>): Promise<void> => {
    setLoading(true);
    setError(null);
    setNotice(null);
    try {
      await action();
      await refresh();
    } catch (caught) {
      setError(caught instanceof Error ? caught.message : "The worksheet operation failed.");
      setLoading(false);
    }
  };

  const runDataAction = async (action: () => Promise<string>): Promise<void> => {
    setBusy(true);
    setError(null);
    setNotice(null);
    try {
      setNotice(await action());
    } catch (caught) {
      setError(caught instanceof Error ? caught.message : "The data operation failed.");
    } finally {
      setBusy(false);
    }
  };

  const runFormulaAction = async (option: ScriptOption, label: string): Promise<void> => {
    if (!isValidTableAlias(tableAlias)) {
      setError(
        "Table alias must start with a letter or underscore and contain only letters, numbers, and underscores."
      );
      setNotice(null);
      return;
    }

    setBusy(true);
    setError(null);
    setNotice(null);
    try {
      setGeneratedScript(await generateSelectedTableScript(option, tableAlias));
      setGeneratedScriptOption(option);
      setNotice(`${label} script generated.`);
    } catch (caught) {
      setError(caught instanceof Error ? caught.message : "The script could not be generated.");
    } finally {
      setBusy(false);
    }
  };

  const changeView = (nextView: View): void => {
    setError(null);
    setNotice(null);
    setView(nextView);
  };

  const updateScriptTypeSetting = (category: ScriptTypeCategory, enabled: boolean): void => {
    const updatedSettings = { ...scriptTypeSettings, [category]: enabled };
    setScriptTypeSettings(updatedSettings);
    if (!enabled && selectedFormula && getScriptTypeCategory(selectedFormula) === category) {
      setSelectedFormula(undefined);
    }
    try {
      window.localStorage.setItem(scriptTypeStorageKey, JSON.stringify(updatedSettings));
      setError(null);
    } catch (caught) {
      setError(caught instanceof Error ? caught.message : "Unable to save script type settings.");
    }
  };

  const availableFormulaOptions = formulaOptions.filter(
    (option) => scriptTypeSettings[getScriptTypeCategory(option.value)]
  );

  return (
    <main className={styles.root}>
      <Navigation view={view} onViewChange={changeView} />
      {error && (
        <MessageBar intent="error">
          <MessageBarBody>{error}</MessageBarBody>
        </MessageBar>
      )}
      {notice && (
        <MessageBar intent="success">
          <MessageBarBody>{notice}</MessageBarBody>
        </MessageBar>
      )}

      {view === "worksheets" ? (
        <ManageSection
          worksheets={worksheets}
          loading={loading}
          working={working}
          hasHiddenWorksheets={hasHiddenWorksheets}
          onRefresh={() => void refresh()}
          onSortAscending={() => void runWorksheetAction(sortWorksheetsAscending)}
          onSortDescending={() => void runWorksheetAction(sortWorksheetsDescending)}
          onVisibilityChange={(id, visibility) =>
            void runWorksheetAction(() => setWorksheetVisibility(id, visibility))
          }
          onActivate={(id) => void runWorksheetAction(() => activateWorksheet(id))}
        />
      ) : view === "data" ? (
        <TransformSection
          working={working}
          busy={busy}
          replacement={replacement}
          delimiter={delimiter}
          dateFormat={dateFormat}
          timeFormat={timeFormat}
          onReplacementChange={setReplacement}
          onDelimiterChange={setDelimiter}
          onDateFormatChange={setDateFormat}
          onTimeFormatChange={setTimeFormat}
          onCleanData={() =>
            void runDataAction(async () => `Cleaned ${await cleanTableData()} cell(s).`)
          }
          onUpdateBlanks={() =>
            void runDataAction(
              async () =>
                `Replaced ${await replaceTableBlanks(replacement)} blank cell(s) with ${replacement}.`
            )
          }
          onSeparateValues={() =>
            void runDataAction(
              async () =>
                `Added ${await separateTableValues(delimiter)} row(s) from the selected column.`
            )
          }
          onFormatDate={() =>
            void runDataAction(async () => {
              await formatSelectedTableColumn(dateFormat);
              return `Formatted the selected table column as ${dateFormat}.`;
            })
          }
          onFormatTime={() =>
            void runDataAction(async () => {
              await formatSelectedTableColumn(timeFormat);
              return `Formatted the selected table column as ${timeFormat}.`;
            })
          }
          onClearInteriorColor={() =>
            void runDataAction(async () => {
              await clearTableInteriorColor();
              return "Cleared table interior colors.";
            })
          }
        />
      ) : view === "formulas" ? (
        <ScriptSection
          options={availableFormulaOptions}
          selectedFormula={selectedFormula}
          generatedScript={generatedScript}
          generatedScriptOption={generatedScriptOption}
          tableAlias={tableAlias}
          working={working}
          busy={busy}
          onFormulaChange={setSelectedFormula}
          onTableAliasChange={setTableAlias}
          onGenerate={(option, label) => void runFormulaAction(option, label)}
          onCopy={() =>
            void runDataAction(async () => {
              await navigator.clipboard.writeText(generatedScript);
              return "Copied generated script to clipboard.";
            })
          }
        />
      ) : (
        <HelpSettingsSection
          metadata={applicationMetadata}
          scriptTypeSettings={scriptTypeSettings}
          onSettingChange={updateScriptTypeSetting}
        />
      )}
    </main>
  );
}

function getScriptTypeCategory(option: ScriptOption): ScriptTypeCategory {
  if (option.startsWith("dql-")) return "DQL";
  if (option.startsWith("tsql-")) return "T-SQL";
  if (option.startsWith("plsql-")) return "PL/SQL";
  return "Code";
}

function isScriptTypeSettings(value: unknown): value is ScriptTypeSettings {
  if (typeof value !== "object" || value === null) return false;
  return scriptTypeCategories.every(
    (category) => typeof (value as Record<string, unknown>)[category] === "boolean"
  );
}
