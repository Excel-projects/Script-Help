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
  Text,
  Tooltip,
  makeStyles,
  tokens,
} from "@fluentui/react-components";
import {
  activateWorksheet,
  calculateNow,
  cleanTableData,
  clearTableInteriorColor,
  formatSelectedTableColumn,
  getShowFormulas,
  listWorksheets,
  removeDuplicateTableRows,
  replaceTableBlanks,
  separateTableValues,
  setWorksheetVisibility,
  sortWorksheetsAscending,
  sortWorksheetsDescending,
  toggleShowFormulas,
  type WorksheetInfo,
  type WorksheetVisibility,
} from "../taskpane";

const useStyles = makeStyles({
  root: { padding: "16px", minHeight: "100vh", boxSizing: "border-box" },
  navigation: { display: "flex", gap: "8px", marginBottom: "16px", flexWrap: "wrap" },
  toolbar: { display: "flex", gap: "8px", marginBottom: "12px", flexWrap: "wrap" },
  section: { display: "grid", gap: "16px" },
  toolRows: { display: "grid", gap: "12px" },
  toolRow: {
    display: "grid",
    gridTemplateColumns: "minmax(150px, 1fr) minmax(0, 1fr)",
    alignItems: "center",
    gap: "12px",
  },
  toolButton: { width: "100%" },
  dateActions: { display: "grid", gap: "8px" },
  input: { backgroundColor: tokens.colorNeutralBackground2 },
  table: { width: "100%" },
  activeRow: { backgroundColor: tokens.colorNeutralBackground1Hover },
  actionCell: { display: "flex", gap: "8px", alignItems: "center" },
  empty: { marginTop: "16px" },
  hint: { color: tokens.colorNeutralForeground2 },
});

type View = "worksheets" | "data";

export default function App(): React.JSX.Element {
  const styles = useStyles();
  const [view, setView] = React.useState<View>("worksheets");
  const [worksheets, setWorksheets] = React.useState<WorksheetInfo[]>([]);
  const [loading, setLoading] = React.useState(true);
  const [busy, setBusy] = React.useState(false);
  const [error, setError] = React.useState<string | null>(null);
  const [notice, setNotice] = React.useState<string | null>(null);
  const [replacement, setReplacement] = React.useState("NULL");
  const [delimiter, setDelimiter] = React.useState(";");
  const [dateFormat, setDateFormat] = React.useState("dd-mmm-yyyy");
  const [timeFormat, setTimeFormat] = React.useState("h:mm:ss AM/PM");
  const [showFormulas, setShowFormulas] = React.useState(false);
  const supportsShowFormulas = Office.context.requirements.isSetSupported("ExcelApiDesktop", "1.1");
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
	if (supportsShowFormulas) {
	  void getShowFormulas()
		.then(setShowFormulas)
		.catch((caught: unknown) => {
		  setError(caught instanceof Error ? caught.message : "Unable to read the Show Formulas setting.");
		});
	}
  }, [supportsShowFormulas]);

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

  const showWorksheets = view === "worksheets";

  return (
	<main className={styles.root}>
	  <div className={styles.navigation} role="tablist" aria-label="Script Help features">
		<Button appearance={showWorksheets ? "primary" : "secondary"} role="tab" aria-selected={showWorksheets} onClick={() => setView("worksheets")}>Worksheets</Button>
		<Button appearance={showWorksheets ? "secondary" : "primary"} role="tab" aria-selected={!showWorksheets} onClick={() => setView("data")}>Data Tools</Button>
	  </div>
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
			<VstoTooltip title="Refresh" description="Refresh the list of sheets and visibility type">
			  <Button appearance="primary" onClick={() => void refresh()} disabled={working}>Refresh</Button>
			</VstoTooltip>
			<VstoTooltip title="A-Z" description="Sort the sheets by name in A-Z order">
			  <Button onClick={() => void runWorksheetAction(sortWorksheetsAscending)} disabled={working || hasHiddenWorksheets}>A-Z</Button>
			</VstoTooltip>
			<VstoTooltip title="Z-A" description="Sort the sheets by name in Z-A order">
			  <Button onClick={() => void runWorksheetAction(sortWorksheetsDescending)} disabled={working || hasHiddenWorksheets}>Z-A</Button>
			</VstoTooltip>
			<Button disabled={working} onClick={() => void runDataAction(async () => { await calculateNow(); return "Calculation complete."; })}>Calculate Now</Button>
			<Button
			  aria-pressed={showFormulas}
			  appearance={showFormulas ? "primary" : "secondary"}
			  disabled={working || !supportsShowFormulas}
			  onClick={() => void runDataAction(async () => {
				const enabled = await toggleShowFormulas();
				setShowFormulas(enabled);
				return enabled ? "Formulas are now displayed." : "Formula results are now displayed.";
			  })}
			>
			  Show Formulas
			</Button>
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
				  <TableHeaderCell>Visibility</TableHeaderCell>
				  <TableHeaderCell>Actions</TableHeaderCell>
				</TableRow>
			  </TableHeader>
			  <TableBody>
				{worksheets.map((worksheet) => (
				  <TableRow key={worksheet.id} className={worksheet.isActive ? styles.activeRow : undefined}>
					<TableCell>{worksheet.name}{worksheet.isActive ? " (active)" : ""}</TableCell>
					<TableCell>
					  <Field>
						<Dropdown
						  aria-label={`Visibility for ${worksheet.name}`}
						  value={worksheet.visibility}
						  selectedOptions={[worksheet.visibility]}
						  onOptionSelect={(_, data) => {
							const optionValue = data.optionValue;
							if (isWorksheetVisibility(optionValue)) {
							  void runWorksheetAction(() => setWorksheetVisibility(worksheet.id, optionValue));
							}
						  }}
						>
						  <Option value="Visible">Visible</Option>
						  <Option value="Hidden">Hidden</Option>
						  <Option value="VeryHidden">Very Hidden</Option>
						</Dropdown>
					  </Field>
					</TableCell>
					<TableCell>
					  <div className={styles.actionCell}>
						<VstoTooltip title="Activate worksheet" description="Make this the active worksheet">
						  <Button
							size="small"
							disabled={worksheet.isActive || working || hasHiddenWorksheets}
							onClick={() => void runWorksheetAction(() => activateWorksheet(worksheet.id))}
						  >
							Activate
						  </Button>
						</VstoTooltip>
					  </div>
					</TableCell>
				  </TableRow>
				))}
			  </TableBody>
			</Table>
		  )}
		</>
	  ) : (
		<section className={styles.section} aria-label="Data cleaning and formatting">
		  <Text className={styles.hint}>Select a cell in the table first. Table actions affect its data rows; date and time formats apply to the selected table column.</Text>
		  <div className={styles.toolRows}>
			<div className={styles.toolRow}>
			  <VstoTooltip title="Clean Data" description="This feature removes all nonprintable characters from text and trims leading and trailing spaces.">
				<Button appearance="primary" className={styles.toolButton} disabled={working} onClick={() => void runDataAction(async () => `Cleaned ${await cleanTableData()} cell(s).`)}>Clean Data</Button>
			  </VstoTooltip>
			</div>
			<div className={styles.toolRow}>
			  <VstoTooltip title="Update blank values" description="Replaces the zero string values">
				<Button className={styles.toolButton} disabled={working} onClick={() => void runDataAction(async () => `Replaced ${await replaceTableBlanks(replacement)} blank cell(s) with ${replacement}.`)}>Update Blanks</Button>
			  </VstoTooltip>
			  <Input
				aria-label="Replacement value"
				className={styles.input}
				value={replacement}
				onChange={(_, data) => setReplacement(data.value)}
				disabled={working}
			  />
			</div>
			<div className={styles.toolRow}>
			  <VstoTooltip title="Separate Values" description="Separate values into new rows from the selected column by a delimited string value setting">
				<Button className={styles.toolButton} disabled={working} onClick={() => void runDataAction(async () => `Added ${await separateTableValues(delimiter)} row(s) from the selected column.`)}>Separate Values</Button>
			  </VstoTooltip>
			  <Input
				aria-label="Delimiter"
				className={styles.input}
				value={delimiter}
				onChange={(_, data) => setDelimiter(data.value)}
				disabled={working}
				maxLength={1}
			  />
			</div>
			<div className={styles.toolRow}>
			  <VstoTooltip title="Format Date Columns" description="Update the default date format of the current column that has a date without a zero string value">
				<Button className={styles.toolButton} disabled={working} onClick={() => void runDataAction(async () => { await formatSelectedTableColumn(dateFormat); return `Formatted the selected table column as ${dateFormat}.`; })}>Format Date</Button>
			  </VstoTooltip>
			  <Input
				aria-label="Date number format"
				className={styles.input}
				value={dateFormat}
				onChange={(_, data) => setDateFormat(data.value)}
				disabled={working}
			  />
			</div>
			<div className={styles.toolRow}>
			  <VstoTooltip title="Format Time Columns" description="Update the default time format of the selected column">
				<Button className={styles.toolButton} disabled={working} onClick={() => void runDataAction(async () => { await formatSelectedTableColumn(timeFormat); return `Formatted the selected table column as ${timeFormat}.`; })}>Format Time</Button>
			  </VstoTooltip>
			  <Input
				aria-label="Time number format"
				className={styles.input}
				value={timeFormat}
				onChange={(_, data) => setTimeFormat(data.value)}
				disabled={working}
			  />
			</div>
			<div className={styles.toolRow}>
			  <Button className={styles.toolButton} disabled={working} onClick={() => void runDataAction(async () => {
				const result = await removeDuplicateTableRows();
				return `Removed ${result.removed} duplicate row(s); ${result.uniqueRemaining} unique row(s) remain.`;
			  })}>Remove Duplicates</Button>
			</div>
			<div className={styles.toolRow}>
			  <VstoTooltip title="Clear Interior Color" description="Clear the interior color of cells in the current table">
				<Button className={styles.toolButton} disabled={working} onClick={() => void runDataAction(async () => { await clearTableInteriorColor(); return "Cleared table interior colors."; })}>Clear Interior Color</Button>
			  </VstoTooltip>
			</div>
		  </div>
		  {busy && <Spinner label="Updating table" />}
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
