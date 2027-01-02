import * as React from "react";
import {
  Button,
  Dropdown,
  Field,
  Option,
  Spinner,
  Table,
  TableBody,
  TableCell,
  TableHeader,
  TableHeaderCell,
  TableRow,
  Text,
} from "@fluentui/react-components";
import {
  ArrowEnterRegular,
  ArrowSortUpLinesRegular,
  ArrowSyncRegular,
  CheckmarkCircle16Regular,
  Eye24Regular,
  EyeOff24Regular,
  LockClosed24Regular,
} from "@fluentui/react-icons";
import type { WorksheetInfo, WorksheetVisibility } from "../taskpane";
import { VstoTooltip } from "./VstoTooltip";
import { useStyles } from "./styles";

export function ManageSection({
  worksheets,
  loading,
  working,
  hasHiddenWorksheets,
  onRefresh,
  onSortAscending,
  onSortDescending,
  onVisibilityChange,
  onActivate,
}: {
  worksheets: WorksheetInfo[];
  loading: boolean;
  working: boolean;
  hasHiddenWorksheets: boolean;
  onRefresh: () => void;
  onSortAscending: () => void;
  onSortDescending: () => void;
  onVisibilityChange: (id: string, visibility: WorksheetVisibility) => void;
  onActivate: (id: string) => void;
}): React.JSX.Element {
  const styles = useStyles();

  return (
    <>
      <Text className={styles.manageDescription}>
        View, sort, activate, and manage worksheet visibility.
      </Text>
      <div className={styles.toolbar}>
        <VstoTooltip title="Refresh" description="Refresh the list of sheets and visibility type">
          <Button icon={<ArrowSyncRegular />} onClick={onRefresh} disabled={working}>
            Refresh
          </Button>
        </VstoTooltip>
        <VstoTooltip title="A-Z" description="Sort the sheets by name in A-Z order">
          <Button
            icon={<ArrowSortUpLinesRegular />}
            onClick={onSortAscending}
            disabled={working || hasHiddenWorksheets}
          >
            A-Z
          </Button>
        </VstoTooltip>
        <VstoTooltip title="Z-A" description="Sort the sheets by name in Z-A order">
          <Button
            icon={<ArrowSortUpLinesRegular style={{ transform: "scaleY(-1)" }} />}
            onClick={onSortDescending}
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
                  {worksheet.isActive && (
                    <CheckmarkCircle16Regular
                      className={styles.activeWorksheetIcon}
                      aria-label="Active worksheet"
                      role="img"
                    />
                  )}
                </TableCell>
                <TableCell className={styles.visibilityCell}>
                  <Field>
                    <Dropdown
                      className={styles.visibilityDropdown}
                      aria-label={`Visibility for ${worksheet.name}`}
                      value={visibilityOptions[worksheet.visibility].label}
                      selectedOptions={[worksheet.visibility]}
                      button={{
                        children: renderVisibilityOption(
                          worksheet.visibility,
                          styles.visibilityOptionContent,
                          styles.visibilityOptionIcon
                        ),
                      }}
                      onOptionSelect={(_, data) => {
                        if (isWorksheetVisibility(data.optionValue)) {
                          onVisibilityChange(worksheet.id, data.optionValue);
                        }
                      }}
                    >
                      {Object.keys(visibilityOptions)
                        .filter(isWorksheetVisibility)
                        .map((value) => {
                          const option = visibilityOptions[value];
                          return (
                            <Option key={value} value={value} text={option.label}>
                              {renderVisibilityOption(
                                value,
                                styles.visibilityOptionContent,
                                styles.visibilityOptionIcon
                              )}
                            </Option>
                          );
                        })}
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
                      onClick={() => onActivate(worksheet.id)}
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
  );
}

const visibilityOptions: Record<
  WorksheetVisibility,
  { label: string; icon: React.ReactElement }
> = {
  Visible: { label: "Visible", icon: <Eye24Regular aria-hidden="true" /> },
  Hidden: { label: "Hidden", icon: <EyeOff24Regular aria-hidden="true" /> },
  VeryHidden: { label: "Very Hidden", icon: <LockClosed24Regular aria-hidden="true" /> },
};

function renderVisibilityOption(
  visibility: WorksheetVisibility,
  contentClassName: string,
  iconClassName: string
): React.ReactElement {
  const option = visibilityOptions[visibility];
  return (
    <span className={contentClassName}>
      <span className={iconClassName}>{option.icon}</span>
      <span>{option.label}</span>
    </span>
  );
}

function isWorksheetVisibility(value: string | undefined): value is WorksheetVisibility {
  return value === "Visible" || value === "Hidden" || value === "VeryHidden";
}
