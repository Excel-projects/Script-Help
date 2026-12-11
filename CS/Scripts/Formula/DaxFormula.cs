using System;
using System.Windows.Forms;
using System.Runtime.InteropServices;
using Excel = Microsoft.Office.Interop.Excel;

namespace ScriptHelp.Scripts
{
    partial class Formula
    {
        public static void DaxDataTable()
        {
            const string scriptColumnName = "DAX DATATABLE SCRIPT";
            Excel.ListObject tbl = null;
            Excel.ListColumn scriptColumn = null;
            bool showScript = false;
            try
            {
                ErrorHandler.CreateLogRecord();
                if (!ErrorHandler.IsValidListObject(true)) { return; }
                Cursor.Current = Cursors.WaitCursor;
                tbl = Globals.ThisAddIn.Application.ActiveCell.ListObject;
                Excel.Range dataBodyRange = tbl.DataBodyRange;
                if (dataBodyRange == null)
                {
                    MessageBox.Show("The table must contain at least one data row.", "No action taken.", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                    return;
                }

                Excel.ListColumns listColumns = tbl.ListColumns;
                int columnCount = listColumns.Count;
                Excel.ListColumn existingScriptColumn = null;
                for (int i = 1; i <= columnCount; i++)
                {
                    Excel.ListColumn col = listColumns[i];
                    if (!string.Equals(col.Name, scriptColumnName, StringComparison.OrdinalIgnoreCase)) { continue; }
                    bool foundFormula = false;
                    foreach (Excel.Range cell in col.DataBodyRange.Cells)
                    {
                        if (cell.Value2 == null && !cell.HasFormula) { continue; }
                        string existingFormula = cell.HasFormula ? cell.Formula as string : null;
                        if (existingFormula == null || !existingFormula.StartsWith("=\"    { \"&", StringComparison.Ordinal))
                        {
                            MessageBox.Show("The column '" + scriptColumnName + "' already exists and contains other data. Rename it before continuing.", "No action taken.", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                            return;
                        }
                        foundFormula = true;
                    }
                    if (!foundFormula || col.Range.EntireColumn.Hidden)
                    {
                        MessageBox.Show("The existing '" + scriptColumnName + "' column must contain generated formulas and be visible. Rename it if it contains source data.", "No action taken.", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                        return;
                    }
                    existingScriptColumn = col;
                }
                var definitions = new System.Collections.Generic.List<string>();
                var expressions = new System.Collections.Generic.List<string>();
                var dateColumns = new System.Collections.Generic.Dictionary<int, Excel.ListColumn>();
                string nullValue = Properties.Settings.Default.Table_ColumnScriptNull.Replace("\"", "\"\"");
                string decimalSeparator = Convert.ToString(Globals.ThisAddIn.Application.International[Excel.XlApplicationInternational.xlDecimalSeparator]).Replace("\"", "\"\"");

                for (int i = 1; i <= columnCount; i++)
                {
                    Excel.ListColumn col = listColumns[i];
                    if (existingScriptColumn != null && col.Index == existingScriptColumn.Index) { continue; }
                    if (col.Range.EntireColumn.Hidden) { continue; }
                    if (col.Name.IndexOfAny(new char[] { '[', ']', '"' }) != -1)
                    {
                        MessageBox.Show("Please remove [, ] or \" from the column header: " + col.Name, "No action taken.", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                        return;
                    }

                    string type = null;
                    foreach (Excel.Range cell in col.DataBodyRange.Cells)
                    {
                        object value = cell.Value2;
                        if (value == null || (value is string && (string.IsNullOrEmpty((string)value) || string.Equals((string)value, Properties.Settings.Default.Table_ColumnScriptNull, StringComparison.OrdinalIgnoreCase)))) { continue; }
                        string cellType;
                        if (value is string) { cellType = "STRING"; }
                        else if (value is bool) { cellType = "BOOLEAN"; }
                        else if (value is double || value is decimal)
                        {
                            double number = Convert.ToDouble(value);
                            if (cell.Value is DateTime) { cellType = "DATETIME"; }
                            else { cellType = number % 1 == 0 && number >= -9223372036854775808.0 && number < 9223372036854775808.0 ? "INTEGER" : "DOUBLE"; }
                        }
                        else
                        {
                            MessageBox.Show("Unsupported or error value in column: " + col.Name, "No action taken.", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                            return;
                        }
                        if (type == null) { type = cellType; }
                        else if ((type == "INTEGER" && cellType == "DOUBLE") || (type == "DOUBLE" && cellType == "INTEGER")) { type = "DOUBLE"; }
                        else if (type != cellType)
                        {
                            MessageBox.Show("Column '" + col.Name + "' contains incompatible data types. Use one data type per column.", "No action taken.", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                            return;
                        }
                    }
                    if (type == null) { type = "STRING"; }
                    definitions.Add("    \"" + col.Name + "\", " + type);
                    string reference = "[@[" + col.Name.Replace("'", "''").Replace("#", "'#").Replace("@", "'@") + "]]";
                    string expression;
                    switch (type)
                    {
                        case "STRING":
                            expression = "CHAR(34)&SUBSTITUTE(" + reference + ",CHAR(34),CHAR(34)&CHAR(34))&CHAR(34)";
                            break;
                        case "BOOLEAN":
                            expression = "IF(" + reference + ",\"TRUE\",\"FALSE\")";
                            break;
                        case "DATETIME":
                            dateColumns.Add(expressions.Count, col);
                            expression = "\"dt\"&CHAR(34)&TEXT(" + reference + ",\"yyyy-mm-dd\")&\"T\"&TEXT(" + reference + ",\"hh:mm:ss\")&CHAR(34)";
                            break;
                        default:
                            expression = "SUBSTITUTE(" + reference + "&\"\",\"" + decimalSeparator + "\",\".\")";
                            break;
                    }
                    expressions.Add("IF(OR(ISBLANK(" + reference + ")," + reference + "=\"\"," + reference + "=\"" + nullValue + "\"),\"BLANK()\"," + expression + ")");
                }
                if (definitions.Count == 0)
                {
                    MessageBox.Show("The table must contain at least one visible data column.", "No action taken.", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                    return;
                }

                var visibleRows = new System.Collections.Generic.List<int>();
                Excel.Range dataRows = dataBodyRange.Rows;
                int rowCount = dataRows.Count;
                for (int i = 1; i <= rowCount; i++)
                {
                    Excel.Range row = dataRows[i];
                    if (!row.EntireRow.Hidden) { visibleRows.Add(i); }
                }
                if (visibleRows.Count == 0)
                {
                    MessageBox.Show("The table must contain at least one visible data row.", "No action taken.", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                    return;
                }

                scriptColumn = existingScriptColumn ?? listColumns.Add();
                if (existingScriptColumn == null) { scriptColumn.Name = scriptColumnName; }
                Excel.Range scriptDataRange = scriptColumn.DataBodyRange;
                scriptDataRange.NumberFormat = "General";
                string formula = "=\"    { \"&" + string.Join("&\", \"&", expressions) + "&\" }\"";
                if (dateColumns.Count == 0)
                {
                    scriptDataRange.SpecialCells(Excel.XlCellType.xlCellTypeVisible).Formula = formula;
                }
                else
                {
                    var dateCells = new System.Collections.Generic.Dictionary<int, Excel.Range>();
                    var dateReferences = new System.Collections.Generic.Dictionary<int, string>();
                    foreach (var dateColumn in dateColumns)
                    {
                        dateCells.Add(dateColumn.Key, dateColumn.Value.DataBodyRange.Cells);
                        dateReferences.Add(dateColumn.Key, "[@[" + dateColumn.Value.Name.Replace("'", "''").Replace("#", "'#").Replace("@", "'@") + "]]");
                    }
                    Excel.Range scriptCells = scriptDataRange.Cells;
                    Excel.WorksheetFunction worksheetFunction = Globals.ThisAddIn.Application.WorksheetFunction;
                    Excel.AutoCorrect autoCorrect = Globals.ThisAddIn.Application.AutoCorrect;
                    bool autoFillFormulas = autoCorrect.AutoFillFormulasInLists;
                    try
                    {
                        autoCorrect.AutoFillFormulasInLists = false;
                        foreach (int rowIndex in visibleRows)
                        {
                            string[] rowExpressions = expressions.ToArray();
                            foreach (var dateColumn in dateColumns)
                            {
                                Excel.Range cell = dateCells[dateColumn.Key][rowIndex, 1];
                                object value = cell.Value2;
                                double day = value is double ? Math.Floor((double)value) : 45474;
                                string format = Convert.ToString(cell.NumberFormat);
                                string midnight = worksheetFunction.Text(day, format);
                                string afternoon = worksheetFunction.Text(day + 0.524259259259, format);
                                if (string.Equals(midnight, afternoon, StringComparison.Ordinal))
                                {
                                    string reference = dateReferences[dateColumn.Key];
                                    rowExpressions[dateColumn.Key] = rowExpressions[dateColumn.Key].Replace("&\"T\"&TEXT(" + reference + ",\"hh:mm:ss\")", string.Empty);
                                }
                            }
                            formula = "=\"    { \"&" + string.Join("&\", \"&", rowExpressions) + "&\" }\"";
                            ((Excel.Range)scriptCells[rowIndex, 1]).Formula = formula;
                        }
                    }
                    finally
                    {
                        autoCorrect.AutoFillFormulasInLists = autoFillFormulas;
                    }
                }
                scriptDataRange.Calculate();
                var rows = new System.Collections.Generic.List<string>();
                Excel.Range resultCells = scriptDataRange.Cells;
                foreach (int rowIndex in visibleRows)
                {
                    Excel.Range scriptCell = resultCells[rowIndex, 1];
                    object value = scriptCell.Value2;
                    if (!(value is string))
                    {
                        throw new InvalidOperationException("The DAX row formula returned an error at table row " + rowIndex + ". Formula: " + scriptCell.Formula);
                    }
                    rows.Add((string)value);
                }
                Excel.Range scriptRange = scriptColumn.Range;
                scriptRange.Columns.AutoFit();
                scriptRange.HorizontalAlignment = Excel.Constants.xlLeft;
                Ribbon.AppVariables.FileType = "SQL";
                Ribbon.AppVariables.ScriptRange = ScriptGenerationHelpers.BuildCommentHeader("DAX DATATABLE", "//", "", true) +
                    Properties.Settings.Default.Table_ColumnTableAlias + " =" + Environment.NewLine +
                    "DATATABLE (" + Environment.NewLine + string.Join("," + Environment.NewLine, definitions) + "," + Environment.NewLine +
                    "    {" + Environment.NewLine + string.Join("," + Environment.NewLine, rows) + Environment.NewLine +
                    "    }" + Environment.NewLine + ")";
                showScript = true;
            }
            catch (System.OutOfMemoryException)
            {
                MessageBox.Show("The amount of records is too big", "No action taken.", MessageBoxButtons.OK, MessageBoxIcon.Information);
            }
            catch (Exception ex)
            {
                ErrorHandler.DisplayMessage(ex);
            }
            finally
            {
                Cursor.Current = Cursors.Arrow;
                if (tbl != null) { Marshal.ReleaseComObject(tbl); }
                if (scriptColumn != null) { Marshal.ReleaseComObject(scriptColumn); }
                if (showScript) { Ribbon.OpenScriptPane(); }
            }
        }

    }
}
