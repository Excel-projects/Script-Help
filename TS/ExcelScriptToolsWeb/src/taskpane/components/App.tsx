import * as React from "react";
import {
  Button,
  Dropdown,
  Field,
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
  makeStyles,
  tokens,
} from "@fluentui/react-components";
import {
  activateWorksheet,
  listWorksheets,
  setWorksheetVisibility,
  sortWorksheetsAscending,
  sortWorksheetsDescending,
  type WorksheetInfo,
  type WorksheetVisibility,
} from "../taskpane";

const useStyles = makeStyles({
  root: { padding: "16px", minHeight: "100vh", boxSizing: "border-box" },
  toolbar: { display: "flex", gap: "8px", marginBottom: "12px", flexWrap: "wrap" },
  table: { width: "100%" },
  activeRow: { backgroundColor: tokens.colorNeutralBackground1Hover },
  actionCell: { display: "flex", gap: "8px", alignItems: "center" },
  empty: { marginTop: "16px" },
});

export default function App(): React.JSX.Element {
  const styles = useStyles();
  const [worksheets, setWorksheets] = React.useState<WorksheetInfo[]>([]);
  const [loading, setLoading] = React.useState(true);
  const [error, setError] = React.useState<string | null>(null);
  const hasHiddenWorksheets = worksheets.some((worksheet) => worksheet.visibility !== "Visible");

  const refresh = React.useCallback(async () => {
	setLoading(true);
	setError(null);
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

  const runAction = async (action: () => Promise<void>): Promise<void> => {
	setLoading(true);
	setError(null);
	try {
	  await action();
	  await refresh();
	} catch (caught) {
	  setError(caught instanceof Error ? caught.message : "The worksheet operation failed.");
	  setLoading(false);
	}
  };

  return (
	<main className={styles.root}>
	  {error && (
		<MessageBar intent="error">
		  <MessageBarBody>{error}</MessageBarBody>
		</MessageBar>
	  )}
	  <div className={styles.toolbar}>
		<Button appearance="primary" onClick={() => void refresh()} disabled={loading}>Refresh</Button>
		<Button onClick={() => void runAction(sortWorksheetsAscending)} disabled={loading || hasHiddenWorksheets}>Sort A-Z</Button>
		<Button onClick={() => void runAction(sortWorksheetsDescending)} disabled={loading || hasHiddenWorksheets}>Sort Z-A</Button>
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
						if (typeof data.optionValue === "string") {
						  void runAction(() => setWorksheetVisibility(worksheet.id, data.optionValue as WorksheetVisibility));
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
					<Button
					  size="small"
					  disabled={worksheet.isActive || loading || hasHiddenWorksheets}
					  onClick={() => void runAction(() => activateWorksheet(worksheet.id))}
					>
					  Activate
					</Button>
				  </div>
				</TableCell>
			  </TableRow>
			))}
		  </TableBody>
		</Table>
	  )}
	</main>
  );
}
