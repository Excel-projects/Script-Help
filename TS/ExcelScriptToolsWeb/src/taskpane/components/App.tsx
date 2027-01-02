import * as React from "react";
import {
  Button,
  Combobox,
  Dropdown,
  Field,
  Input,
  MessageBar,
  MessageBarBody,
  Option,
  Spinner,
  Switch,
  Table,
  TableBody,
  TableCell,
  TableHeader,
  TableHeaderCell,
  TableRow,
  Tab,
  TabList,
  Text,
  Tooltip,
  makeStyles,
  tokens,
} from "@fluentui/react-components";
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
  type WorksheetVisibility,
} from "../taskpane";
import { isValidTableAlias, type ScriptOption } from "../scriptGenerators";
import {
  ArrowEnterRegular,
  ArrowSortUpLinesRegular,
  ArrowSyncRegular,
  ArrowSplitRegular,
  ArrowSwapRegular,
  BookInformationRegular,
  BugRegular,
  BroomRegular,
  CalendarDateRegular,
  ClockRegular,
  CopyRegular,
  EraserRegular,
  PlayRegular,
} from "@fluentui/react-icons";
import { highlightScript } from "../syntaxHighlighting";

declare const __APP_METADATA__: {
  name: string;
  version: string;
  releaseDate: string;
};

const applicationMetadata =
  typeof __APP_METADATA__ === "undefined"
    ? { name: "Script Tools", version: "1.0.0.0", releaseDate: "07-Dec-2026" }
    : __APP_METADATA__;

const useStyles = makeStyles({
  root: { padding: "16px", minHeight: "100vh", boxSizing: "border-box" },
  navigation: { marginBottom: "16px" },
  navigationTab: {
    width: "100px",
    boxSizing: "border-box",
    justifyContent: "center",
    fontSize: "16px",
    fontWeight: tokens.fontWeightBold,
  },
  helpSection: { display: "grid", gap: "12px", minWidth: 0 },
  helpDescription: {
    display: "block",
    marginTop: "4px",
    color: tokens.colorNeutralForeground2,
    overflowWrap: "anywhere",
  },
  helpInformation: {
    display: "grid",
    gridTemplateColumns: "64px minmax(0, 1fr)",
    alignItems: "center",
    gap: "12px",
    padding: "12px",
    border: `1px solid ${tokens.colorNeutralStroke1}`,
    borderRadius: tokens.borderRadiusMedium,
    backgroundColor: "#E3F3DD",
  },
  helpLogo: { width: "64px", height: "64px", objectFit: "contain" },
  appMetadata: {
    display: "grid",
    gridTemplateColumns: "max-content minmax(0, 1fr)",
    gap: "8px 16px",
    padding: "16px",
    borderRadius: tokens.borderRadiusMedium,
    backgroundColor: "#E3F3DD",
  },
  metadataLabel: { color: tokens.colorNeutralForeground2 },
  metadataValue: { fontWeight: tokens.fontWeightMedium, overflowWrap: "anywhere" },
  copyright: { display: "block", marginTop: 0, color: tokens.colorNeutralForeground2 },
  helpActions: { display: "flex", gap: "8px", flexWrap: "wrap", marginTop: "12px" },
  helpAction: { flex: "1 1 140px", minWidth: 0 },
  settingsSection: {
    display: "grid",
    gap: "4px",
    borderTop: `1px solid ${tokens.colorNeutralStroke2}`,
    paddingTop: "16px",
  },
  settingsDescription: { color: tokens.colorNeutralForeground2 },
  settingsRows: { display: "grid", marginTop: "4px" },
  settingsRow: {
    display: "grid",
    gridTemplateColumns: "minmax(0, 1fr) auto",
    alignItems: "center",
    minHeight: "40px",
    borderBottom: `1px solid ${tokens.colorNeutralStroke2}`,
  },
  settingsRowLast: { borderBottom: 0 },
  settingsSwitch: { justifySelf: "end" },
  toolbar: { display: "flex", gap: "8px", marginBottom: "12px", paddingTop: "12px", flexWrap: "wrap" },
  section: { display: "grid", gap: "16px" },
  scriptResult: { display: "grid", gap: 0 },
  scriptActions: { display: "flex", gap: "8px" },
  toolRows: { display: "grid", gap: "12px" },
  toolRow: {
    display: "grid",
    gridTemplateColumns: "minmax(150px, 1fr) minmax(0, 1fr)",
    alignItems: "center",
    columnGap: "12px",
    rowGap: "12px",
  },
  toolButton: { width: "100%" },
  formulaSelectionRow: { display: "flex", gap: "12px", alignItems: "center", flexWrap: "wrap" },
  formulaDropdown: {
    flex: "0 1 220px",
    width: "220px",
    maxWidth: "100%",
    minWidth: 0,
    boxSizing: "border-box",
  },
  tableAliasInput: { flex: "0 1 140px", minWidth: "100px" },
  scriptPreview: {
    whiteSpace: "pre-wrap",
    overflowWrap: "anywhere",
    maxHeight: "360px",
    overflowY: "auto",
    padding: "12px",
    border: `1px solid ${tokens.colorNeutralStroke1}`,
    borderRadius: "4px",
    backgroundColor: tokens.colorNeutralBackground2,
    fontFamily: "monospace",
    fontSize: "12px",
  },
  input: { width: "100%", minWidth: 0, backgroundColor: tokens.colorNeutralBackground2 },
  table: { width: "100%", tableLayout: "fixed" },
  worksheetNameCell: {
    minWidth: 0,
    overflow: "hidden",
    textOverflow: "ellipsis",
    whiteSpace: "nowrap",
  },
  activeRow: { backgroundColor: tokens.colorNeutralBackground1Hover },
  visibilityCell: { width: "160px", boxSizing: "border-box" },
  visibilityDropdown: { width: "100%", minWidth: 0 },
  actionsCell: { width: "128px", boxSizing: "border-box" },
  activateButton: { marginRight: "8px" },
  empty: { marginTop: "16px" },
  hint: { color: tokens.colorNeutralForeground2 },
  manageDescription: { display: "block", color: tokens.colorNeutralForeground2 },
});

type View = "worksheets" | "data" | "formulas" | "help";
type ScriptTypeCategory = "DQL" | "T-SQL" | "PL/SQL" | "Code";
type ScriptTypeSettings = Record<ScriptTypeCategory, boolean>;

const scriptTypeStorageKey = "scriptTools.scriptTypeSettings";
const defaultScriptTypeSettings: ScriptTypeSettings = {
  DQL: false,
  "T-SQL": true,
  "PL/SQL": false,
  Code: true,
};
const scriptTypeCategories: ScriptTypeCategory[] = ["DQL", "T-SQL", "PL/SQL", "Code"];

const dateFormatOptions = [
  "d-mmm",
  "d-mmm-yy",
  "d/mm/yyyy",
  "dd-mmm-yyyy",
  "dd-mmm-yyyy hh:mm",
  "mmm-yy",
  "yyyy-mm-dd",
];
const timeFormatOptions = ["h:mm:ss AM/PM", "hh:mm", "hh:mm:ss", "hh:mm:ss.s"];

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
      setError("Table alias must start with a letter or underscore and contain only letters, numbers, and underscores.");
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

  const showWorksheets = view === "worksheets";
  const showDataTools = view === "data";
  const showFormulaTools = view === "formulas";

  return (
    <main className={styles.root}>
      <TabList
        className={styles.navigation}
        aria-label="Script Tools features"
        selectedValue={view}
        onTabSelect={(_, data) => {
          if (
            data.value === "worksheets" ||
            data.value === "data" ||
            data.value === "formulas" ||
            data.value === "help"
          ) {
            changeView(data.value);
          }
        }}
      >
        <Tab className={styles.navigationTab} value="data">Transform</Tab>
        <Tab className={styles.navigationTab} value="formulas">Script</Tab>
        <Tab className={styles.navigationTab} value="worksheets">Manage</Tab>
        <Tab className={styles.navigationTab} value="help">Help</Tab>
      </TabList>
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

      {showWorksheets ? (
        <>
          <Text className={styles.manageDescription}>
            View, sort, activate, and manage worksheet visibility.
          </Text>
          <div className={styles.toolbar}>
            <VstoTooltip
              title="Refresh"
              description="Refresh the list of sheets and visibility type"
            >
              <Button
                icon={<ArrowSyncRegular />}
                onClick={() => void refresh()}
                disabled={working}
              >
                Refresh
              </Button>
            </VstoTooltip>
            <VstoTooltip title="A-Z" description="Sort the sheets by name in A-Z order">
              <Button
                icon={<ArrowSortUpLinesRegular />}
                onClick={() => void runWorksheetAction(sortWorksheetsAscending)}
                disabled={working || hasHiddenWorksheets}
              >
                A-Z
              </Button>
            </VstoTooltip>
            <VstoTooltip title="Z-A" description="Sort the sheets by name in Z-A order">
              <Button
                icon={<ArrowSortUpLinesRegular style={{ transform: "scaleY(-1)" }} />}
                onClick={() => void runWorksheetAction(sortWorksheetsDescending)}
                disabled={working || hasHiddenWorksheets}
              >
                Z-A
              </Button>
            </VstoTooltip>
          </div>

          {loading ? (
            <Spinner label="Working with the workbook" />
          ) : worksheets.length === 0 ? (
            <Text className={styles.empty}>No worksheets were found.</Text>
          ) : (
            <Table aria-label="Workbook worksheets" className={styles.table}>
              <TableHeader>
                <TableRow>
                  <TableHeaderCell>Name</TableHeaderCell>
                  <TableHeaderCell className={styles.visibilityCell}>Visibility</TableHeaderCell>
                  <TableHeaderCell className={styles.actionsCell}>Actions</TableHeaderCell>
                </TableRow>
              </TableHeader>
              <TableBody>
                {worksheets.map((worksheet) => (
                  <TableRow
                    key={worksheet.id}
                    className={worksheet.isActive ? styles.activeRow : undefined}
                  >
                    <TableCell
                      className={styles.worksheetNameCell}
                      title={`${worksheet.name}${worksheet.isActive ? " (active)" : ""}`}
                    >
                      {worksheet.name}
                      {worksheet.isActive ? " (active)" : ""}
                    </TableCell>
                    <TableCell className={styles.visibilityCell}>
                      <Field>
                        <Dropdown
                          className={styles.visibilityDropdown}
                          aria-label={`Visibility for ${worksheet.name}`}
                          value={worksheet.visibility}
                          selectedOptions={[worksheet.visibility]}
                          onOptionSelect={(_, data) => {
                            const optionValue = data.optionValue;
                            if (isWorksheetVisibility(optionValue)) {
                              void runWorksheetAction(() =>
                                setWorksheetVisibility(worksheet.id, optionValue)
                              );
                            }
                          }}
                        >
                          <Option value="Visible">Visible</Option>
                          <Option value="Hidden">Hidden</Option>
                          <Option value="VeryHidden">Very Hidden</Option>
                        </Dropdown>
                      </Field>
                    </TableCell>
                    <TableCell className={styles.actionsCell}>
                      <VstoTooltip
                        title="Activate worksheet"
                        description="Make this the active worksheet"
                      >
                        <Button
                          className={styles.activateButton}
                          icon={<ArrowEnterRegular />}
                          disabled={worksheet.isActive || working || hasHiddenWorksheets}
                          onClick={() =>
                            void runWorksheetAction(() => activateWorksheet(worksheet.id))
                          }
                        >
                          Activate
                        </Button>
                      </VstoTooltip>
                    </TableCell>
                  </TableRow>
                ))}
              </TableBody>
            </Table>
          )}
        </>
      ) : view === "data" ? (
        <section className={styles.section} aria-label="Data cleaning and formatting">
          <Text className={styles.hint}>
            Select a cell in the table first. Table actions affect its data rows; date and time
            formats apply to the selected table column.
          </Text>
          <div className={styles.toolRows}>
            <div className={styles.toolRow}>
              <VstoTooltip
                title="Clean Data"
                description="This feature removes all nonprintable characters from text and trims leading and trailing spaces."
              >
                <Button
                  className={styles.toolButton}
                  icon={<BroomRegular />}
                  disabled={working}
                  onClick={() =>
                    void runDataAction(async () => `Cleaned ${await cleanTableData()} cell(s).`)
                  }
                >
                  Clean Data
                </Button>
              </VstoTooltip>
            </div>
            <div className={styles.toolRow}>
              <VstoTooltip
                title="Update blank values"
                description="Replaces the zero string values"
              >
                <Button
                  className={styles.toolButton}
                  icon={<ArrowSwapRegular />}
                  disabled={working}
                  onClick={() =>
                    void runDataAction(
                      async () =>
                        `Replaced ${await replaceTableBlanks(replacement)} blank cell(s) with ${replacement}.`
                    )
                  }
                >
                  Update Blanks
                </Button>
              </VstoTooltip>
              <VstoTooltip
                title="Replacement value"
                description="Text to insert into blank table cells. The default value is NULL."
              >
                <Input
                  id="replacement-value"
                  aria-label="Replacement value"
                  className={styles.input}
                  value={replacement}
                  onChange={(_, data) => setReplacement(data.value)}
                  disabled={working}
                />
              </VstoTooltip>
            </div>
            <div className={styles.toolRow}>
              <VstoTooltip
                title="Separate Values"
                description="Separate values into new rows from the selected column by a delimited string value setting"
              >
                <Button
                  className={styles.toolButton}
                  icon={<ArrowSplitRegular />}
                  disabled={working}
                  onClick={() =>
                    void runDataAction(
                      async () =>
                        `Added ${await separateTableValues(delimiter)} row(s) from the selected column.`
                    )
                  }
                >
                  Separate Values
                </Button>
              </VstoTooltip>
              <VstoTooltip
                title="Delimiter"
                description="Single character used to split values from the selected table column into separate rows."
              >
                <Input
                  id="value-delimiter"
                  aria-label="Delimiter"
                  className={styles.input}
                  value={delimiter}
                  onChange={(_, data) => setDelimiter(data.value)}
                  disabled={working}
                  maxLength={1}
                />
              </VstoTooltip>
            </div>
            <div className={styles.toolRow}>
              <VstoTooltip
                title="Format Date Columns"
                description="Update the default date format of the current column that has a date without a zero string value"
              >
                <Button
                  className={styles.toolButton}
                  icon={<CalendarDateRegular />}
                  disabled={working}
                  onClick={() =>
                    void runDataAction(async () => {
                      await formatSelectedTableColumn(dateFormat);
                      return `Formatted the selected table column as ${dateFormat}.`;
                    })
                  }
                >
                  Format Date
                </Button>
              </VstoTooltip>
              <VstoTooltip
                title="Date format"
                description="Choose an Excel number format to apply to the selected table column."
              >
                <Combobox
                  id="date-number-format"
                  aria-label="Date format"
                  className={styles.input}
                  freeform
                  value={dateFormat}
                  onChange={(event) => setDateFormat(event.currentTarget.value)}
                  onOptionSelect={(_, data) => {
                    if (data.optionValue) setDateFormat(data.optionValue);
                  }}
                  disabled={working}
                >
                  {dateFormatOptions.map((format) => (
                    <Option key={format} value={format}>
                      {format}
                    </Option>
                  ))}
                </Combobox>
              </VstoTooltip>
            </div>
            <div className={styles.toolRow}>
              <VstoTooltip
                title="Format Time Columns"
                description="Update the default time format of the selected column"
              >
                <Button
                  className={styles.toolButton}
                  icon={<ClockRegular />}
                  disabled={working}
                  onClick={() =>
                    void runDataAction(async () => {
                      await formatSelectedTableColumn(timeFormat);
                      return `Formatted the selected table column as ${timeFormat}.`;
                    })
                  }
                >
                  Format Time
                </Button>
              </VstoTooltip>
              <VstoTooltip
                title="Time format"
                description="Choose an Excel number format to apply to the selected table column."
              >
                <Combobox
                  id="time-number-format"
                  aria-label="Time format"
                  className={styles.input}
                  freeform
                  value={timeFormat}
                  onChange={(event) => setTimeFormat(event.currentTarget.value)}
                  onOptionSelect={(_, data) => {
                    if (data.optionValue) setTimeFormat(data.optionValue);
                  }}
                  disabled={working}
                >
                  {timeFormatOptions.map((format) => (
                    <Option key={format} value={format}>
                      {format}
                    </Option>
                  ))}
                </Combobox>
              </VstoTooltip>
            </div>
            <div className={styles.toolRow}>
              <VstoTooltip
                title="Clear Interior Color"
                description="Clear the interior color of cells in the current table"
              >
                <Button
                  className={styles.toolButton}
                  icon={<EraserRegular />}
                  disabled={working}
                  onClick={() =>
                    void runDataAction(async () => {
                      await clearTableInteriorColor();
                      return "Cleared table interior colors.";
                    })
                  }
                >
                  Clear Interior Color
                </Button>
              </VstoTooltip>
            </div>
          </div>
          {busy && <Spinner label="Updating table" />}
        </section>
      ) : view === "formulas" ? (
        <section className={styles.section} aria-label="Script and formula generation">
          <Text className={styles.hint}>
            Select a cell in an Excel table, choose a script type, then generate it. Output is shown
            here and does not change the workbook. For update and merge scripts, mark key columns
            with a WHERE prefix or replace the TODO match-key placeholder before running the script.
          </Text>
          <div className={styles.formulaSelectionRow}>
            <Dropdown
              className={styles.formulaDropdown}
              aria-label="Script type"
              placeholder="Select a script type"
              value={availableFormulaOptions.find((option) => option.value === selectedFormula)?.label ?? ""}
              selectedOptions={selectedFormula ? [selectedFormula] : []}
              onOptionSelect={(_, data) => {
                const option = availableFormulaOptions.find((item) => item.value === data.optionValue);
                setSelectedFormula(option?.value);
              }}
              disabled={working || availableFormulaOptions.length === 0}
            >
              {availableFormulaOptions.map((option) => (
                <Option key={option.value} value={option.value}>
                  {option.label}
                </Option>
              ))}
            </Dropdown>
            <VstoTooltip
              title="Table Alias"
              description="Used as the table name in generated scripts. Start with a letter or underscore and use only letters, numbers, and underscores."
            >
              <Input
                className={styles.tableAliasInput}
                aria-label="Table alias"
                value={tableAlias}
                onChange={(_, data) => setTableAlias(data.value)}
                placeholder="Table alias"
                disabled={working}
              />
            </VstoTooltip>
            <Button
              appearance="primary"
              icon={<PlayRegular />}
              disabled={working || !selectedFormula || !availableFormulaOptions.some((option) => option.value === selectedFormula)}
              onClick={() => {
                const option = availableFormulaOptions.find((item) => item.value === selectedFormula);
                if (option) void runFormulaAction(option.value, option.label);
              }}
            >
              Generate
            </Button>
          </div>
          {busy && <Spinner label="Generating script" />}
          {generatedScript && (
            <div className={styles.scriptResult}>
              <div className={styles.scriptActions}>
                <Button
                  icon={<CopyRegular />}
                  disabled={working}
                  onClick={() =>
                    void runDataAction(async () => {
                      await navigator.clipboard.writeText(generatedScript);
                      return "Copied generated script to clipboard.";
                    })
                  }
                >
                  Copy
                </Button>
              </div>
              <pre className={styles.scriptPreview}>
                {highlightScript(generatedScript, generatedScriptOption).map((token, index) => (
                  <span key={index} style={token.color ? { color: token.color } : undefined}>
                    {token.text}
                  </span>
                ))}
              </pre>
            </div>
          )}
        </section>
      ) : (
        <section className={styles.helpSection} aria-label="Help and settings">
          <div className={styles.helpInformation}>
            <img className={styles.helpLogo} src="assets/logo-filled.png" alt="Script Tools logo" />
            <div className={styles.appMetadata} aria-label="Add-in information">
              <Text className={styles.metadataLabel}>Add-in</Text>
              <Text className={styles.metadataValue}>{applicationMetadata.name}</Text>
              <Text className={styles.metadataLabel}>Version</Text>
              <Text className={styles.metadataValue}>{applicationMetadata.version}</Text>
              <Text className={styles.metadataLabel}>Release Date</Text>
              <Text className={styles.metadataValue}>{applicationMetadata.releaseDate}</Text>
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
                icon={<BookInformationRegular aria-hidden="true" />}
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
                    onChange={(_, data) => updateScriptTypeSetting(category, data.checked)}
                  />
                </div>
              ))}
            </div>
          </section>
        </section>
      )}
    </main>
  );
}

function VstoTooltip({
  title,
  description,
  children,
}: {
  title: string;
  description: string;
  children: React.ReactElement;
}): React.JSX.Element {
  return (
    <Tooltip
      content={
        <>
          <Text weight="semibold">{title}</Text>
          <br />
          {description}
        </>
      }
      relationship="description"
    >
      {children}
    </Tooltip>
  );
}

function isWorksheetVisibility(value: string | undefined): value is WorksheetVisibility {
  return value === "Visible" || value === "Hidden" || value === "VeryHidden";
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
