import * as React from "react";
import {
  Button,
  Dropdown,
  Field,
  Input,
  MessageBar,
  MessageBarBody,
  Option,
  Spinner,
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
import type { ScriptOption } from "../scriptGenerators";
import { highlightScript } from "../syntaxHighlighting";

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
  toolbar: { display: "flex", gap: "8px", marginBottom: "12px", flexWrap: "wrap" },
  section: { display: "grid", gap: "16px" },
  scriptResult: { display: "grid", gap: 0 },
  scriptActions: { display: "flex", gap: "8px" },
  toolRows: { display: "grid", gap: "12px" },
  toolRow: {
    display: "grid",
    gridTemplateColumns: "minmax(150px, 1fr) minmax(110px, auto) minmax(0, 1fr)",
    alignItems: "center",
    columnGap: 0,
    rowGap: "12px",
  },
  toolButton: { width: "100%" },
  toolInputLabel: { marginLeft: "12px", whiteSpace: "nowrap" },
  formulaSelectionRow: { display: "flex", gap: "12px", alignItems: "center" },
  formulaDropdown: { flexGrow: 1 },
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
  input: { backgroundColor: tokens.colorNeutralBackground2 },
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
});

type View = "worksheets" | "data" | "formulas";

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
  const [selectedFormula, setSelectedFormula] = React.useState<ScriptOption | undefined>();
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
    setBusy(true);
    setError(null);
    setNotice(null);
    try {
      setGeneratedScript(await generateSelectedTableScript(option));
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
            data.value === "formulas"
          ) {
            changeView(data.value);
          }
        }}
      >
        <Tab className={styles.navigationTab} value="data">Transform</Tab>
        <Tab className={styles.navigationTab} value="formulas">Code</Tab>
        <Tab className={styles.navigationTab} value="worksheets">Manage</Tab>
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
          <div className={styles.toolbar}>
            <VstoTooltip
              title="Refresh"
              description="Refresh the list of sheets and visibility type"
            >
              <Button onClick={() => void refresh()} disabled={working}>
                Refresh
              </Button>
            </VstoTooltip>
            <VstoTooltip title="A-Z" description="Sort the sheets by name in A-Z order">
              <Button
                onClick={() => void runWorksheetAction(sortWorksheetsAscending)}
                disabled={working || hasHiddenWorksheets}
              >
                A-Z
              </Button>
            </VstoTooltip>
            <VstoTooltip title="Z-A" description="Sort the sheets by name in Z-A order">
              <Button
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
              <label className={styles.toolInputLabel} htmlFor="replacement-value">
                Replacement:
              </label>
              <Input
                id="replacement-value"
                className={styles.input}
                value={replacement}
                onChange={(_, data) => setReplacement(data.value)}
                disabled={working}
              />
            </div>
            <div className={styles.toolRow}>
              <VstoTooltip
                title="Separate Values"
                description="Separate values into new rows from the selected column by a delimited string value setting"
              >
                <Button
                  className={styles.toolButton}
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
              <label className={styles.toolInputLabel} htmlFor="value-delimiter">
                Delimiter:
              </label>
              <Input
                id="value-delimiter"
                className={styles.input}
                value={delimiter}
                onChange={(_, data) => setDelimiter(data.value)}
                disabled={working}
                maxLength={1}
              />
            </div>
            <div className={styles.toolRow}>
              <VstoTooltip
                title="Format Date Columns"
                description="Update the default date format of the current column that has a date without a zero string value"
              >
                <Button
                  className={styles.toolButton}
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
              <label className={styles.toolInputLabel} htmlFor="date-number-format">
                Format:
              </label>
              <Input
                id="date-number-format"
                className={styles.input}
                value={dateFormat}
                onChange={(_, data) => setDateFormat(data.value)}
                disabled={working}
              />
            </div>
            <div className={styles.toolRow}>
              <VstoTooltip
                title="Format Time Columns"
                description="Update the default time format of the selected column"
              >
                <Button
                  className={styles.toolButton}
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
              <label className={styles.toolInputLabel} htmlFor="time-number-format">
                Format:
              </label>
              <Input
                id="time-number-format"
                className={styles.input}
                value={timeFormat}
                onChange={(_, data) => setTimeFormat(data.value)}
                disabled={working}
              />
            </div>
            <div className={styles.toolRow}>
              <VstoTooltip
                title="Clear Interior Color"
                description="Clear the interior color of cells in the current table"
              >
                <Button
                  className={styles.toolButton}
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
      ) : (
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
              value={formulaOptions.find((option) => option.value === selectedFormula)?.label ?? ""}
              selectedOptions={selectedFormula ? [selectedFormula] : []}
              onOptionSelect={(_, data) => {
                const option = formulaOptions.find((item) => item.value === data.optionValue);
                setSelectedFormula(option?.value);
              }}
              disabled={working}
            >
              {formulaOptions.map((option) => (
                <Option key={option.value} value={option.value}>
                  {option.label}
                </Option>
              ))}
            </Dropdown>
            <Button
              appearance="primary"
              disabled={working || !selectedFormula}
              onClick={() => {
                const option = formulaOptions.find((item) => item.value === selectedFormula);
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
