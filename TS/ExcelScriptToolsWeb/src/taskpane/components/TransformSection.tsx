import * as React from "react";
import { Button, Combobox, Input, Option, Spinner, Text } from "@fluentui/react-components";
import {
  ArrowSplitRegular,
  ArrowSwapRegular,
  BroomRegular,
  CalendarDateRegular,
  ClockRegular,
  EraserRegular,
} from "@fluentui/react-icons";
import { VstoTooltip } from "./VstoTooltip";
import { useStyles } from "./styles";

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

export function TransformSection({
  working,
  busy,
  replacement,
  delimiter,
  dateFormat,
  timeFormat,
  onReplacementChange,
  onDelimiterChange,
  onDateFormatChange,
  onTimeFormatChange,
  onCleanData,
  onUpdateBlanks,
  onSeparateValues,
  onFormatDate,
  onFormatTime,
  onClearInteriorColor,
}: {
  working: boolean;
  busy: boolean;
  replacement: string;
  delimiter: string;
  dateFormat: string;
  timeFormat: string;
  onReplacementChange: (value: string) => void;
  onDelimiterChange: (value: string) => void;
  onDateFormatChange: (value: string) => void;
  onTimeFormatChange: (value: string) => void;
  onCleanData: () => void;
  onUpdateBlanks: () => void;
  onSeparateValues: () => void;
  onFormatDate: () => void;
  onFormatTime: () => void;
  onClearInteriorColor: () => void;
}): React.JSX.Element {
  const styles = useStyles();

  return (
    <section className={styles.section} aria-label="Data cleaning and formatting">
      <Text className={styles.hint}>
        Select a cell in the table first. Table actions affect its data rows; date and time formats
        apply to the selected table column.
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
              onClick={onCleanData}
            >
              Clean Data
            </Button>
          </VstoTooltip>
        </div>
        <div className={styles.toolRow}>
          <VstoTooltip title="Update blank values" description="Replaces the zero string values">
            <Button
              className={styles.toolButton}
              icon={<ArrowSwapRegular />}
              disabled={working}
              onClick={onUpdateBlanks}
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
              onChange={(_, data) => onReplacementChange(data.value)}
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
              onClick={onSeparateValues}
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
              onChange={(_, data) => onDelimiterChange(data.value)}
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
              onClick={onFormatDate}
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
              onChange={(event) => onDateFormatChange(event.currentTarget.value)}
              onOptionSelect={(_, data) => {
                if (data.optionValue) onDateFormatChange(data.optionValue);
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
              onClick={onFormatTime}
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
              onChange={(event) => onTimeFormatChange(event.currentTarget.value)}
              onOptionSelect={(_, data) => {
                if (data.optionValue) onTimeFormatChange(data.optionValue);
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
              onClick={onClearInteriorColor}
            >
              Clear Interior Color
            </Button>
          </VstoTooltip>
        </div>
      </div>
      {busy && <Spinner label="Updating table" />}
    </section>
  );
}
