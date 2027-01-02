import { generateScript, type ScriptOption, type ScriptTableData } from "./scriptGenerators";

export type WorksheetVisibility = "Visible" | "Hidden" | "VeryHidden";

export interface WorksheetInfo {
  id: string;
  name: string;
  position: number;
  visibility: WorksheetVisibility;
  isActive: boolean;
}

const cleanedCellColor = "#87CEEB";

export async function generateSelectedTableScript(
  option: ScriptOption,
  tableAlias: string
): Promise<string> {
  return Excel.run(async (context) => {
    const activeCell = context.workbook.getActiveCell();
    activeCell.load("rowIndex,columnIndex");
    const tables = activeCell.getTables();
    tables.load("items/name");
    await context.sync();

    const candidates = tables.items.map((table) => {
      const range = table.getRange();
      range.load("rowIndex,columnIndex,rowCount,columnCount");
      table.rows.load("count");
      return { table, range };
    });
    await context.sync();

    const selected = candidates.find(
      ({ range }) =>
        activeCell.rowIndex >= range.rowIndex &&
        activeCell.rowIndex < range.rowIndex + range.rowCount &&
        activeCell.columnIndex >= range.columnIndex &&
        activeCell.columnIndex < range.columnIndex + range.columnCount
    );
    if (!selected) {
      throw new Error("Select a cell inside an Excel table before generating a script.");
    }
    if (selected.table.rows.count === 0) {
      throw new Error("The selected table has no data rows.");
    }

    const headerRange = selected.table.getHeaderRowRange();
    const bodyRange = selected.table.getDataBodyRange();
    headerRange.load("values");
    bodyRange.load("values");
    bodyRange.load("numberFormat");
    await context.sync();

    const headers = headerRange.values[0].map((value) => String(value ?? ""));
    const sourceIndexes = headers
      .map((header, index) => ({ header, index }))
      .filter(({ header }) => !isGeneratedScriptColumn(header));
    const numberFormats = bodyRange.numberFormat;
    const tableData: ScriptTableData = {
      headers: sourceIndexes.map(({ header }) => header),
      rows: bodyRange.values.map((row, rowIndex) =>
        sourceIndexes.map(({ index }) =>
          toScriptCellValue(row[index], numberFormats[rowIndex][index])
        )
      ),
    };

    return generateScript(option, tableData, tableAlias);
  });
}

function isGeneratedScriptColumn(header: string): boolean {
  return (
    /^SCRIPT$/i.test(header.trim()) ||
    /^DAX DATATABLE SCRIPT$/i.test(header.trim()) ||
    /^SELECT .* FROM \(VALUES$/i.test(header.trim())
  );
}

function toScriptCellValue(
  value: unknown,
  numberFormat: unknown
): string | number | boolean | Date | null {
  if (value === null || value === undefined || value === "") return null;
  if (typeof value === "string" || typeof value === "boolean") return value;
  if (typeof value === "number" && Number.isFinite(value)) {
    return isDateNumberFormat(numberFormat) ? excelSerialToDate(value) : value;
  }
  return String(value);
}

function isDateNumberFormat(numberFormat: unknown): boolean {
  if (typeof numberFormat !== "string") return false;
  const tokens = numberFormat.replace(/"(?:""|[^"])*"/g, "").replace(/\\.|_.|\*./g, "");
  const formatCodes = tokens.replace(/\[[^\]]*\]/g, "");
  return /[yd]/i.test(formatCodes) || (/[m]/i.test(formatCodes) && !/[hs]/i.test(formatCodes));
}

function excelSerialToDate(serial: number): Date {
  const adjustedSerial = serial < 60 ? serial + 1 : serial;
  return new Date(Date.UTC(1899, 11, 30) + adjustedSerial * 24 * 60 * 60 * 1000);
}

export async function listWorksheets(): Promise<WorksheetInfo[]> {
  return Excel.run(async (context) => {
    const worksheets = context.workbook.worksheets;
    worksheets.load("id,name,position,visibility");
    const active = context.workbook.worksheets.getActiveWorksheet();
    active.load("id");
    await context.sync();

    return worksheets.items.map((worksheet) => ({
      id: worksheet.id,
      name: worksheet.name,
      position: worksheet.position,
      visibility: visibilityName(worksheet.visibility),
      isActive: worksheet.id === active.id,
    }));
  });
}

export async function activateWorksheet(id: string): Promise<void> {
  await Excel.run(async (context) => {
    const worksheet = context.workbook.worksheets.getItem(id);
    worksheet.activate();
    await context.sync();
  });
}

export async function setWorksheetVisibility(
  id: string,
  visibility: WorksheetVisibility
): Promise<void> {
  await Excel.run(async (context) => {
    const worksheet = context.workbook.worksheets.getItem(id);
    worksheet.visibility = toExcelVisibility(visibility);
    await context.sync();
  });
}

export async function sortWorksheetsDescending(): Promise<void> {
  await sortWorksheets(false);
}

export async function sortWorksheetsAscending(): Promise<void> {
  await sortWorksheets(true);
}

export async function calculateNow(): Promise<void> {
  await Excel.run(async (context) => {
    context.workbook.application.calculate(Excel.CalculationType.recalculate);
    await context.sync();
  });
}

export async function getShowFormulas(): Promise<boolean> {
  ensureShowFormulasSupported();
  return Excel.run(async (context) => {
    const window = context.workbook.application.windows.getItemAt(0);
    window.load("showFormulas");
    await context.sync();
    return window.showFormulas;
  });
}

export async function toggleShowFormulas(): Promise<boolean> {
  ensureShowFormulasSupported();
  return Excel.run(async (context) => {
    const window = context.workbook.application.windows.getItemAt(0);
    window.load("showFormulas");
    await context.sync();
    window.showFormulas = !window.showFormulas;
    await context.sync();
    return window.showFormulas;
  });
}

function ensureShowFormulasSupported(): void {
  if (!Office.context.requirements.isSetSupported("ExcelApiDesktop", "1.1")) {
    throw new Error("Show Formulas is available only in Excel desktop.");
  }
}

export async function cleanTableData(): Promise<number> {
  return withActiveTable(async (context, table, _activeColumn, rowCount) => {
    if (rowCount === 0) {
      return 0;
    }

    const body = table.getDataBodyRange();
    body.load("values,formulas");
    await context.sync();

    const formulas = body.formulas;
    const values = body.values;
    const cleanedCells: Array<[number, number, string]> = [];
    let cleanedCount = 0;

    for (let rowIndex = 0; rowIndex < values.length; rowIndex += 1) {
      for (let columnIndex = 0; columnIndex < values[rowIndex].length; columnIndex += 1) {
        const value = values[rowIndex][columnIndex];
        const formula = formulas[rowIndex][columnIndex];
        if (typeof value !== "string" || (typeof formula === "string" && formula.startsWith("="))) {
          continue;
        }

        const cleaned = value
          .trim()
          .split("")
          .filter((character) => character.charCodeAt(0) >= 32)
          .join("");
        if (cleaned !== value) {
          cleanedCells.push([rowIndex, columnIndex, cleaned]);
          cleanedCount += 1;
        }
      }
    }

    if (cleanedCount > 0) {
      for (const [rowIndex, columnIndex, cleaned] of cleanedCells) {
        const cell = body.getCell(rowIndex, columnIndex);
        cell.values = [[cleaned]];
        cell.format.fill.color = cleanedCellColor;
      }
      await context.sync();
    }

    return cleanedCount;
  });
}

export async function replaceTableBlanks(replacement: string): Promise<number> {
  if (!replacement) {
    throw new Error("Enter a replacement value for blank cells.");
  }

  return withActiveTable(async (context, table, _activeColumn, rowCount) => {
    if (rowCount === 0) {
      return 0;
    }

    const body = table.getDataBodyRange();
    body.load("values,formulas");
    await context.sync();

    const formulas = body.formulas;
    const values = body.values;
    let replacedCount = 0;
    for (let rowIndex = 0; rowIndex < values.length; rowIndex += 1) {
      for (let columnIndex = 0; columnIndex < values[rowIndex].length; columnIndex += 1) {
        if (values[rowIndex][columnIndex] === null && formulas[rowIndex][columnIndex] === "") {
          body.getCell(rowIndex, columnIndex).values = [[replacement]];
          replacedCount += 1;
        }
      }
    }

    if (replacedCount > 0) {
      await context.sync();
    }
    return replacedCount;
  });
}

export async function separateTableValues(delimiter: string): Promise<number> {
  if (delimiter.length !== 1) {
    throw new Error("Enter a single-character delimiter.");
  }

  return withActiveTable(async (context, table, activeColumn, rowCount) => {
    if (rowCount === 0) {
      return 0;
    }

    const body = table.getDataBodyRange();
    body.load("values");
    await context.sync();

    const rows = body.values;
    let insertedCount = 0;
    for (let rowIndex = rows.length - 1; rowIndex >= 0; rowIndex -= 1) {
      const value = rows[rowIndex][activeColumn];
      if (typeof value !== "string" || !value.includes(delimiter)) {
        continue;
      }

      const parts = value.split(delimiter).map((part) => part.trim());
      const newRows = parts.slice(1).map((part) => {
        const newRow = rows[rowIndex].map(toTableCellValue);
        newRow[activeColumn] = part;
        return newRow;
      });

      body.getCell(rowIndex, activeColumn).values = [[parts[0]]];
      if (newRows.length > 0) {
        table.rows.add(rowIndex + 1, newRows);
        insertedCount += newRows.length;
      }
    }

    if (
      insertedCount > 0 ||
      rows.some(
        (row) => typeof row[activeColumn] === "string" && row[activeColumn].includes(delimiter)
      )
    ) {
      await context.sync();
    }
    return insertedCount;
  });
}

export async function formatSelectedTableColumn(format: string): Promise<void> {
  validateNumberFormat(format);
  await withActiveTable(async (context, table, activeColumn, rowCount) => {
    if (rowCount === 0) {
      throw new Error("The selected table has no data rows to format.");
    }

    const column = table.columns.getItemAt(activeColumn).getDataBodyRange();
    column.numberFormat = Array.from({ length: rowCount }, () => [format]);
    column.format.horizontalAlignment = "Center";
    await context.sync();
  });
}

export async function formatAllDateColumns(format: string): Promise<number> {
  validateNumberFormat(format);
  return withActiveTable(async (context, table, _activeColumn, rowCount) => {
    if (rowCount === 0) {
      return 0;
    }

    const columns = table.columns;
    columns.load("count");
    await context.sync();

    const dataRanges = Array.from({ length: columns.count }, (_, index) =>
      columns.getItemAt(index).getDataBodyRange()
    );
    for (const range of dataRanges) {
      range.load("values,numberFormat");
    }
    await context.sync();

    let formattedCount = 0;
    for (const range of dataRanges) {
      const values = range.values;
      let firstValue: unknown;
      let numberFormat: unknown;
      for (let rowIndex = 0; rowIndex < values.length; rowIndex += 1) {
        const value = values[rowIndex][0];
        if (value !== null && value !== "") {
          firstValue = value;
          numberFormat = range.numberFormat[rowIndex][0];
          break;
        }
      }

      if (isDateColumn(firstValue, numberFormat)) {
        range.numberFormat = Array.from({ length: values.length }, () => [format]);
        range.format.horizontalAlignment = "Center";
        formattedCount += 1;
      }
    }

    if (formattedCount > 0) {
      await context.sync();
    }
    return formattedCount;
  });
}

export async function clearTableInteriorColor(): Promise<void> {
  await withActiveTable(async (context, table, _activeColumn, rowCount) => {
    if (rowCount > 0) {
      const body = table.getDataBodyRange();
      body.format.fill.clear();
      body.format.font.color = "#000000";
    }

    const header = table.getHeaderRowRange();
    header.format.fill.clear();
    header.format.horizontalAlignment = "Center";
    header.format.verticalAlignment = "Center";
    await context.sync();
  });
}

export async function removeDuplicateTableRows(): Promise<{
  removed: number;
  uniqueRemaining: number;
}> {
  return withActiveTable(async (context, table, _activeColumn, rowCount) => {
    if (rowCount === 0) {
      return { removed: 0, uniqueRemaining: 0 };
    }

    const columns = table.columns;
    columns.load("count");
    await context.sync();

    const result = table.getDataBodyRange().removeDuplicates(
      Array.from({ length: columns.count }, (_, index) => index),
      false
    );
    result.load("removed,uniqueRemaining");
    await context.sync();

    return { removed: result.removed, uniqueRemaining: result.uniqueRemaining };
  });
}

async function sortWorksheets(ascending: boolean): Promise<void> {
  await Excel.run(async (context) => {
    const worksheets = context.workbook.worksheets;
    worksheets.load("name,position");
    await context.sync();

    const ordered = [...worksheets.items].sort(
      (left, right) =>
        left.name.localeCompare(right.name, undefined, { sensitivity: "base" }) *
        (ascending ? 1 : -1)
    );

    for (let index = 0; index < ordered.length; index += 1) {
      ordered[index].position = index;
    }

    await context.sync();
  });
}

async function withActiveTable<T>(
  action: (
    context: Excel.RequestContext,
    table: Excel.Table,
    activeColumn: number,
    rowCount: number
  ) => Promise<T>
): Promise<T> {
  return Excel.run(async (context) => {
    const activeCell = context.workbook.getActiveCell();
    activeCell.load("rowIndex,columnIndex");
    const tables = activeCell.getTables();
    tables.load("items/name");
    await context.sync();

    const tableRanges = tables.items.map((table) => {
      const range = table.getRange();
      range.load("rowIndex,rowCount,columnIndex,columnCount");
      table.rows.load("count");
      return { table, range };
    });
    await context.sync();

    const match = tableRanges.find(
      ({ range }) =>
        activeCell.rowIndex >= range.rowIndex &&
        activeCell.rowIndex < range.rowIndex + range.rowCount &&
        activeCell.columnIndex >= range.columnIndex &&
        activeCell.columnIndex < range.columnIndex + range.columnCount
    );
    if (!match) {
      throw new Error("Select a cell inside an Excel table before using a data tool.");
    }

    return action(
      context,
      match.table,
      activeCell.columnIndex - match.range.columnIndex,
      match.table.rows.count
    );
  });
}

function validateNumberFormat(format: string): void {
  if (!format.trim()) {
    throw new Error("Enter a number format.");
  }
}

function toTableCellValue(value: unknown): boolean | string | number {
  if (typeof value === "boolean" || typeof value === "string" || typeof value === "number") {
    return value;
  }
  return "";
}

function isDateColumn(value: unknown, numberFormat: unknown): boolean {
  if (typeof numberFormat === "string") {
    const normalizedFormat = numberFormat.replace(/"[^"]*"|\[[^\]]*\]|\\./g, "").toLowerCase();
    if (normalizedFormat === "mm:ss.0" || /[dy]/.test(normalizedFormat)) {
      return true;
    }
  }

  return typeof value === "string" && !Number.isNaN(Date.parse(value));
}

function visibilityName(visibility: unknown): WorksheetVisibility {
  switch (visibility) {
    case Excel.SheetVisibility.hidden:
    case "Hidden":
      return "Hidden";
    case Excel.SheetVisibility.veryHidden:
    case "VeryHidden":
      return "VeryHidden";
    default:
      return "Visible";
  }
}

function toExcelVisibility(visibility: WorksheetVisibility): Excel.SheetVisibility {
  switch (visibility) {
    case "Hidden":
      return Excel.SheetVisibility.hidden;
    case "VeryHidden":
      return Excel.SheetVisibility.veryHidden;
    default:
      return Excel.SheetVisibility.visible;
  }
}
