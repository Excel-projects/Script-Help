using System;
using System.Windows.Forms;
using System.Runtime.InteropServices;
using Excel = Microsoft.Office.Interop.Excel;

namespace ScriptHelp.Scripts
{
    class Formula
    {
        static Formula()
        {
        }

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
                if (tbl.DataBodyRange == null)
                {
                    MessageBox.Show("The table must contain at least one data row.", "No action taken.", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                    return;
                }

                int columnCount = tbl.ListColumns.Count;
                Excel.ListColumn existingScriptColumn = null;
                for (int i = 1; i <= columnCount; i++)
                {
                    Excel.ListColumn col = tbl.ListColumns[i];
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
                    Excel.ListColumn col = tbl.ListColumns[i];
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
                for (int i = 1; i <= tbl.DataBodyRange.Rows.Count; i++)
                {
                    Excel.Range row = tbl.DataBodyRange.Rows[i];
                    if (!row.EntireRow.Hidden) { visibleRows.Add(i); }
                }
                if (visibleRows.Count == 0)
                {
                    MessageBox.Show("The table must contain at least one visible data row.", "No action taken.", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                    return;
                }

                scriptColumn = existingScriptColumn ?? tbl.ListColumns.Add();
                if (existingScriptColumn == null) { scriptColumn.Name = scriptColumnName; }
                scriptColumn.DataBodyRange.NumberFormat = "General";
                string formula = "=\"    { \"&" + string.Join("&\", \"&", expressions) + "&\" }\"";
                if (dateColumns.Count == 0)
                {
                    scriptColumn.DataBodyRange.SpecialCells(Excel.XlCellType.xlCellTypeVisible).Formula = formula;
                }
                else
                {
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
                                Excel.Range cell = dateColumn.Value.DataBodyRange.Cells[rowIndex, 1];
                                object value = cell.Value2;
                                double day = value is double ? Math.Floor((double)value) : 45474;
                                string format = Convert.ToString(cell.NumberFormat);
                                string midnight = Globals.ThisAddIn.Application.WorksheetFunction.Text(day, format);
                                string afternoon = Globals.ThisAddIn.Application.WorksheetFunction.Text(day + 0.524259259259, format);
                                if (string.Equals(midnight, afternoon, StringComparison.Ordinal))
                                {
                                    string reference = "[@[" + dateColumn.Value.Name.Replace("'", "''").Replace("#", "'#").Replace("@", "'@") + "]]";
                                    rowExpressions[dateColumn.Key] = rowExpressions[dateColumn.Key].Replace("&\"T\"&TEXT(" + reference + ",\"hh:mm:ss\")", string.Empty);
                                }
                            }
                            formula = "=\"    { \"&" + string.Join("&\", \"&", rowExpressions) + "&\" }\"";
                            ((Excel.Range)scriptColumn.DataBodyRange.Cells[rowIndex, 1]).Formula = formula;
                        }
                    }
                    finally
                    {
                        autoCorrect.AutoFillFormulasInLists = autoFillFormulas;
                    }
                }
                scriptColumn.DataBodyRange.Calculate();
                var rows = new System.Collections.Generic.List<string>();
                foreach (int rowIndex in visibleRows)
                {
                    Excel.Range scriptCell = scriptColumn.DataBodyRange.Cells[rowIndex, 1];
                    object value = scriptCell.Value2;
                    if (!(value is string))
                    {
                        throw new InvalidOperationException("The DAX row formula returned an error at table row " + rowIndex + ". Formula: " + scriptCell.Formula);
                    }
                    rows.Add((string)value);
                }
                scriptColumn.Range.Columns.AutoFit();
                scriptColumn.Range.HorizontalAlignment = Excel.Constants.xlLeft;
                Ribbon.AppVariables.FileType = "SQL";
                Ribbon.AppVariables.ScriptRange = ScriptGenerator.BuildCommentHeader("DAX DATATABLE", "//", "", true) +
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

        public static void DqlAppend()
        {
            Excel.ListObject tbl = null;
            Excel.ListColumn sqlCol = null;
            try
            {
                ErrorHandler.CreateLogRecord();
                if (ErrorHandler.IsValidListObject(true) == false) { return; };
                string lastColumnName = Properties.Settings.Default.Table_ColumnTableAlias;
                string tableAlias = Properties.Settings.Default.Table_ColumnTableAlias;
                string sqlColName = string.Empty;
                int columnCount = 0;

                sqlColName = Properties.Settings.Default.Table_ColumnName;
                tbl = Globals.ThisAddIn.Application.ActiveCell.ListObject;
                int lastColumnIndex = tbl.Range.Columns.Count;
                sqlCol = tbl.ListColumns[lastColumnIndex];

                if (sqlCol.Name == sqlColName)
                {
                    lastColumnName = sqlCol.Name;
                }
                else
                {
                    sqlCol = tbl.ListColumns.Add();
                    sqlCol.Name = lastColumnName;
                    lastColumnIndex = tbl.Range.Columns.Count;
                }

                sqlCol.DataBodyRange.NumberFormat = "General";
                string formula = string.Empty;
                string qt = string.Empty;
                bool afterWhere = false;

                foreach (Excel.ListColumn col in tbl.ListColumns)
                {
                    switch (col.Name.IndexOfAny(new char[] { '[', ']', '"' }))
                    {
                        case -1:
                            break;
                        default:
                            MessageBox.Show("Please remove one of these incorrect characters in a column header" + Environment.NewLine + " [ " + Environment.NewLine + " ] " + Environment.NewLine + "\" " + Environment.NewLine + "Column Name: " + col.Name, "No action taken.", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                            return;
                    }
                    if (col.Name == lastColumnName | col.Range.EntireColumn.Hidden)
                    {
                        //DO NOTHING - because the column is hidden or the last column with the sql script
                    }
                    else
                    {
                        if (!string.IsNullOrEmpty(formula))
                        {
                            formula = formula + " & \" \" & ";
                        }
                        if (columnCount == 0)
                        {
                            Ribbon.AppVariables.FirstColumnName = col.Name;
                        }
                        columnCount += 1;
                        qt = Ribbon.ApplyTextQuotes(col);
                        string colRef = Ribbon.GetColumnFormat(col).ToString();
                        colRef = colRef.Replace("'", "''");
                        colRef = colRef.Replace("#", "'#");
                        colRef = "SUBSTITUTE(" + colRef + ", " + "\"" + qt + "\", \"" + qt + qt + "\")";

                        string valuePrefix = string.Empty;
                        string columnName = col.Name;
                        string firstPart = columnName.Substring(0, columnName.LastIndexOf(" ") + 1);
                        if (String.Compare(firstPart.Trim(), "WHERE", true) == 0)
                        {
                            valuePrefix = "\"" + col.Name + " = \" & ";
                            afterWhere = true;
                        }
                        else
                        {
                            if (afterWhere == true)
                            {
                                valuePrefix = "\"AND " + col.Name + " = \" & ";
                            }
                            else
                            {
                                valuePrefix = "\"APPEND " + col.Name + " = \" & ";
                            }
                        }
                        if (Ribbon.GetSqlDataType(col) == Properties.Settings.Default.Column_TypeDate)
                        {
                            formula += valuePrefix + "\"DATE(" + qt + "\" & " + colRef + " & \"" + qt + ", " + qt + Properties.Settings.Default.Table_ColumnFormatDate + qt + ")\"";
                        }
                        else
                        {
                            formula += valuePrefix + "\"" + qt + "\" & " + colRef + " & \"" + qt + "\"";
                        }
                    }
                }
                //replace NULL values with DQL format
                formula = "SUBSTITUTE(" + formula + ", \"'" + Properties.Settings.Default.Table_ColumnScriptNull + "', '" + Properties.Settings.Default.Table_ColumnFormatDate + "'\", \"'nulldate'\")";
                formula = "SUBSTITUTE(" + formula + ", \"'" + Properties.Settings.Default.Table_ColumnScriptNull + "'\", \"nullstring\")";
                formula = "SUBSTITUTE(" + formula + ", \"" + Properties.Settings.Default.Table_ColumnScriptNull + "\", \"nullint\")";

                string whereCheck = string.Empty;
                if (afterWhere == false)
                {
                    whereCheck = " & \" WHERE \" ";
                }
                formula = "=\"UPDATE " + tableAlias + " objects \" & " + formula + whereCheck + " & CHAR(10) & \"GO \"";
                tbl.ShowTotals = false;
                lastColumnName = sqlColName;  // maximum header characters are 255
                tbl.HeaderRowRange[lastColumnIndex].Value2 = lastColumnName;
                try
                {
                    sqlCol.DataBodyRange.SpecialCells(Excel.XlCellType.xlCellTypeVisible).Rows.Formula = formula;
                    sqlCol.Range.Columns.AutoFit();
                    sqlCol.Range.HorizontalAlignment = Excel.Constants.xlLeft;
                    sqlCol.Range.WrapText = true;
                    sqlCol.DataBodyRange.Copy();
                    Ribbon.AppVariables.FileType = "DQL";
                    Ribbon.AppVariables.ScriptRange = (string)Clipboard.GetData(DataFormats.Text);
                    Ribbon.AppVariables.ScriptRange = Ribbon.AppVariables.ScriptRange.Replace(@"""", String.Empty);
                }
                catch (System.Runtime.InteropServices.COMException)
                {
                    Ribbon.AppVariables.ScriptRange = "There was an issue creating the Excel formula." + Environment.NewLine + Environment.NewLine + "Formula: " + Environment.NewLine + formula;
                }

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
                Cursor.Current = System.Windows.Forms.Cursors.Arrow;
                if (tbl != null)
                    Marshal.ReleaseComObject(tbl);
                if (sqlCol != null)
                    Marshal.ReleaseComObject(sqlCol);
                Ribbon.OpenScriptPane();
            }
        }

        public static void DqlAppendLocked()
        {
            Excel.ListObject tbl = null;
            Excel.ListColumn sqlCol = null;
            try
            {
                ErrorHandler.CreateLogRecord();
                if (ErrorHandler.IsValidListObject(true) == false) { return; };
                string lastColumnName = Properties.Settings.Default.Table_ColumnTableAlias;
                string tableAlias = Properties.Settings.Default.Table_ColumnTableAlias;
                string sqlColName = string.Empty;
                int columnCount = 0;

                sqlColName = Properties.Settings.Default.Table_ColumnName;
                tbl = Globals.ThisAddIn.Application.ActiveCell.ListObject;
                int lastColumnIndex = tbl.Range.Columns.Count;
                sqlCol = tbl.ListColumns[lastColumnIndex];

                if (sqlCol.Name == sqlColName)
                {
                    lastColumnName = sqlCol.Name;
                }
                else
                {
                    sqlCol = tbl.ListColumns.Add();
                    sqlCol.Name = lastColumnName;
                    lastColumnIndex = tbl.Range.Columns.Count;
                }

                sqlCol.DataBodyRange.NumberFormat = "General";
                string formula = string.Empty;
                string qt = string.Empty;
                bool afterWhere = false;
                string whereClause = string.Empty;

                foreach (Excel.ListColumn col in tbl.ListColumns)
                {
                    switch (col.Name.IndexOfAny(new char[] { '[', ']', '"' }))
                    {
                        case -1:
                            break;
                        default:
                            MessageBox.Show("Please remove one of these incorrect characters in a column header" + Environment.NewLine + " [ " + Environment.NewLine + " ] " + Environment.NewLine + "\" " + Environment.NewLine + "Column Name: " + col.Name, "No action taken.", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                            return;
                    }
                    if (col.Name == lastColumnName | col.Range.EntireColumn.Hidden)
                    {
                        //DO NOTHING - because the column is hidden or the last column with the sql script
                    }
                    else
                    {
                        if (!string.IsNullOrEmpty(formula))
                        {
                            formula = formula + " & \" \" & ";
                        }
                        if (columnCount == 0)
                        {
                            Ribbon.AppVariables.FirstColumnName = col.Name;
                        }
                        columnCount += 1;
                        qt = Ribbon.ApplyTextQuotes(col);
                        string colRef = Ribbon.GetColumnFormat(col).ToString();
                        colRef = colRef.Replace("'", "''");
                        colRef = colRef.Replace("#", "'#");
                        colRef = "SUBSTITUTE(" + colRef + ", " + "\"" + qt + "\", \"" + qt + qt + "\")";

                        string valuePrefix = string.Empty;
                        string columnName = col.Name;
                        string firstPart = columnName.Substring(0, columnName.LastIndexOf(" ") + 1);
                        if (String.Compare(firstPart.Trim(), "WHERE", true) == 0)
                        {
                            valuePrefix = "\"" + col.Name + " = \" & ";
                            afterWhere = true;
                        }
                        else
                        {
                            if (afterWhere == true)
                            {
                                valuePrefix = "\"AND " + col.Name + " = \" & ";
                            }
                            else
                            {
                                valuePrefix = "\"APPEND " + col.Name + " = \" & ";
                            }
                        }
                        if (Ribbon.GetSqlDataType(col) == Properties.Settings.Default.Column_TypeDate)
                        {
                            if (afterWhere == true)
                            {
                                whereClause += valuePrefix + "\"DATE(" + qt + "\" & " + colRef + " & \"" + qt + ", " + qt + Properties.Settings.Default.Table_ColumnFormatDate + qt + ")\"";

                            }
                            formula += valuePrefix + "\"DATE(" + qt + "\" & " + colRef + " & \"" + qt + ", " + qt + Properties.Settings.Default.Table_ColumnFormatDate + qt + ")\"";
                        }
                        else
                        {
                            if (afterWhere == true)
                            {
                                whereClause += valuePrefix + "\"" + qt + "\" & " + colRef + " & \"" + qt + "\"";
                            }
                            formula += valuePrefix + "\"" + qt + "\" & " + colRef + " & \"" + qt + "\"";
                        }
                    }
                }
                //replace NULL values with DQL format
                formula = "SUBSTITUTE(" + formula + ", \"'" + Properties.Settings.Default.Table_ColumnScriptNull + "', '" + Properties.Settings.Default.Table_ColumnFormatDate + "'\", \"'nulldate'\")";
                formula = "SUBSTITUTE(" + formula + ", \"'" + Properties.Settings.Default.Table_ColumnScriptNull + "'\", \"nullstring\")";
                formula = "SUBSTITUTE(" + formula + ", \"" + Properties.Settings.Default.Table_ColumnScriptNull + "\", \"nullint\")";

                string whereCheck = string.Empty;
                if (afterWhere == false)
                {
                    MessageBox.Show("This update statement must have a WHERE clause.", "No action taken.", MessageBoxButtons.OK, MessageBoxIcon.Information);
                    whereCheck = " & \" WHERE \" ";
                }
                string formulaUnlock = "\"UPDATE " + tableAlias + "(all) objects SET r_immutable_flag = 0 \" & " + whereClause + " & CHAR(10) & \"GO \"  & CHAR(10) & ";
                string formulaLock = "\"UPDATE " + tableAlias + "(all) objects SET r_immutable_flag = 1 \" & " + whereClause + " & CHAR(10) & \"GO \"";
                formula = "=" + formulaUnlock + "\"UPDATE " + tableAlias + "(all) objects \" & " + formula + whereCheck + " & CHAR(10) & \"GO \" & CHAR(10) & " + formulaLock;
                tbl.ShowTotals = false;
                lastColumnName = sqlColName;  // maximum header characters are 255
                tbl.HeaderRowRange[lastColumnIndex].Value2 = lastColumnName;
                try
                {
                    sqlCol.DataBodyRange.SpecialCells(Excel.XlCellType.xlCellTypeVisible).Rows.Formula = formula;
                    sqlCol.Range.Columns.AutoFit();
                    sqlCol.Range.HorizontalAlignment = Excel.Constants.xlLeft;
                    sqlCol.Range.WrapText = true;
                    sqlCol.DataBodyRange.Copy();
                    Ribbon.AppVariables.FileType = "DQL";
                    Ribbon.AppVariables.ScriptRange = (string)Clipboard.GetData(DataFormats.Text);
                    Ribbon.AppVariables.ScriptRange = Ribbon.AppVariables.ScriptRange.Replace(@"""", String.Empty);
                }
                catch (System.Runtime.InteropServices.COMException)
                {
                    Ribbon.AppVariables.ScriptRange = "There was an issue creating the Excel formula." + Environment.NewLine + Environment.NewLine + "Formula: " + Environment.NewLine + formula;
                }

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
                Cursor.Current = System.Windows.Forms.Cursors.Arrow;
                if (tbl != null)
                    Marshal.ReleaseComObject(tbl);
                if (sqlCol != null)
                    Marshal.ReleaseComObject(sqlCol);
                Ribbon.OpenScriptPane();
            }
        }

        public static void DqlCreate()
        {
            Excel.ListObject tbl = null;
            Excel.ListColumn sqlCol = null;
            try
            {
                ErrorHandler.CreateLogRecord();
                if (ErrorHandler.IsValidListObject(true) == false) { return; };
                string lastColumnName = Properties.Settings.Default.Table_ColumnTableAlias;
                string tableAlias = Properties.Settings.Default.Table_ColumnTableAlias;
                string sqlColName = string.Empty;
                int columnCount = 0;

                sqlColName = Properties.Settings.Default.Table_ColumnName;
                tbl = Globals.ThisAddIn.Application.ActiveCell.ListObject;
                int lastColumnIndex = tbl.Range.Columns.Count;
                sqlCol = tbl.ListColumns[lastColumnIndex];
                if (sqlCol.Name == sqlColName)
                {
                    lastColumnName = sqlCol.Name;
                }
                else
                {
                    sqlCol = tbl.ListColumns.Add();
                    sqlCol.Name = lastColumnName;
                    lastColumnIndex = tbl.Range.Columns.Count;
                }

                sqlCol.DataBodyRange.NumberFormat = "General";
                string formula = string.Empty;
                string qt = string.Empty;

                foreach (Excel.ListColumn col in tbl.ListColumns)
                {
                    if (col.Name.IndexOfAny(new char[] { '[', ']', '"' }) != -1)
                    {
                        MessageBox.Show("Please remove one of these incorrect characters in a column header" + Environment.NewLine + " [ " + Environment.NewLine + " ] " + Environment.NewLine + "\" " + Environment.NewLine + "Column Name: " + col.Name, "No action taken.", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                        return;
                    }
                    if (col.Name == lastColumnName | col.Range.EntireColumn.Hidden)
                    {
                        //DO NOTHING - because the column is hidden or the last column with the sql script
                    }
                    else
                    {
                        if (!string.IsNullOrEmpty(formula))
                        {
                            formula = formula + " & CHAR(10) & \",\" & ";
                        }
                        if (columnCount == 0)
                        {
                            Ribbon.AppVariables.FirstColumnName = col.Name;
                        }
                        columnCount += 1;
                        qt = Ribbon.ApplyTextQuotes(col);
                        string colRef = Ribbon.GetColumnFormat(col).ToString();
                        colRef = colRef.Replace("'", "''");
                        colRef = colRef.Replace("#", "'#");
                        colRef = "SUBSTITUTE(" + colRef + ", " + "\"" + qt + "\", \"" + qt + qt + "\")";
                        string valuePrefix = string.Empty;
                        valuePrefix = "\" SET " + col.Name + " = \" & ";
                        if (Ribbon.GetSqlDataType(col) == Properties.Settings.Default.Column_TypeDate)
                        {
                            formula += valuePrefix + "\"DATE(" + qt + "\" & " + colRef + " & \"" + qt + ", " + qt + Properties.Settings.Default.Table_ColumnFormatDate + qt + ")\"";
                        }
                        else
                        {
                            formula += valuePrefix + "\"" + qt + "\" & " + colRef + " & \"" + qt + "\"";
                        }
                    }
                }
                //replace NULL values with DQL format
                formula = "SUBSTITUTE(" + formula + ", \"'" + Properties.Settings.Default.Table_ColumnScriptNull + "', '" + Properties.Settings.Default.Table_ColumnFormatDate + "'\", \"'nulldate'\")";
                formula = "SUBSTITUTE(" + formula + ", \"'" + Properties.Settings.Default.Table_ColumnScriptNull + "'\", \"nullstring\")";
                formula = "SUBSTITUTE(" + formula + ", \"" + Properties.Settings.Default.Table_ColumnScriptNull + "\", \"nullint\")";

                formula = "=\"CREATE " + tableAlias + " objects \" & CHAR(10) & " + formula + " & \"; \" & CHAR(10) & \"GO \"";
                tbl.ShowTotals = false;
                lastColumnName = sqlColName;  // maximum header characters are 255
                tbl.HeaderRowRange[lastColumnIndex].Value2 = lastColumnName;
                try
                {
                    sqlCol.DataBodyRange.SpecialCells(Excel.XlCellType.xlCellTypeVisible).Rows.Formula = formula;
                    sqlCol.Range.Columns.AutoFit();
                    sqlCol.Range.HorizontalAlignment = Excel.Constants.xlLeft;
                    sqlCol.Range.WrapText = true;
                    sqlCol.DataBodyRange.Copy();
                    Ribbon.AppVariables.FileType = "DQL";
                    Ribbon.AppVariables.ScriptRange = (string)Clipboard.GetData(DataFormats.Text);
                    Ribbon.AppVariables.ScriptRange = Ribbon.AppVariables.ScriptRange.Replace(@"""", String.Empty);
                }
                catch (System.Runtime.InteropServices.COMException)
                {
                    Ribbon.AppVariables.ScriptRange = "There was an issue creating the Excel formula." + Environment.NewLine + Environment.NewLine + "Formula: " + Environment.NewLine + formula;
                }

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
                Cursor.Current = System.Windows.Forms.Cursors.Arrow;
                if (tbl != null)
                    Marshal.ReleaseComObject(tbl);
                if (sqlCol != null)
                    Marshal.ReleaseComObject(sqlCol);
                Ribbon.OpenScriptPane();
            }
        }

        public static void DqlTruncateAppend()
        {
            Excel.ListObject tbl = null;
            Excel.ListColumn sqlCol = null;
            try
            {
                ErrorHandler.CreateLogRecord();
                if (ErrorHandler.IsValidListObject(true) == false) { return; };
                string lastColumnName = Properties.Settings.Default.Table_ColumnTableAlias;
                string tableAlias = Properties.Settings.Default.Table_ColumnTableAlias;
                string sqlColName = string.Empty;
                int columnCount = 0;

                sqlColName = Properties.Settings.Default.Table_ColumnName;
                tbl = Globals.ThisAddIn.Application.ActiveCell.ListObject;
                int lastColumnIndex = tbl.Range.Columns.Count;
                sqlCol = tbl.ListColumns[lastColumnIndex];

                if (sqlCol.Name == sqlColName)
                {
                    lastColumnName = sqlCol.Name;
                }
                else
                {
                    sqlCol = tbl.ListColumns.Add();
                    sqlCol.Name = lastColumnName;
                    lastColumnIndex = tbl.Range.Columns.Count;
                }

                sqlCol.DataBodyRange.NumberFormat = "General";
                string formula = string.Empty;
                string qt = string.Empty;
                bool afterWhere = false;

                foreach (Excel.ListColumn col in tbl.ListColumns)
                {
                    switch (col.Name.IndexOfAny(new char[] { '[', ']', '"' }))
                    {
                        case -1:
                            break;
                        default:
                            MessageBox.Show("Please remove one of these incorrect characters in a column header" + Environment.NewLine + " [ " + Environment.NewLine + " ] " + Environment.NewLine + "\" " + Environment.NewLine + "Column Name: " + col.Name, "No action taken.", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                            return;
                    }
                    if (col.Name == lastColumnName | col.Range.EntireColumn.Hidden)
                    {
                        //DO NOTHING - because the column is hidden or the last column with the sql script
                    }
                    else
                    {
                        if (!string.IsNullOrEmpty(formula))
                        {
                            formula = formula + " & \" \" & ";
                        }
                        if (columnCount == 0)
                        {
                            Ribbon.AppVariables.FirstColumnName = col.Name;
                        }
                        columnCount += 1;
                        qt = Ribbon.ApplyTextQuotes(col);
                        string colRef = Ribbon.GetColumnFormat(col).ToString();
                        colRef = colRef.Replace("'", "''");
                        colRef = colRef.Replace("#", "'#");
                        colRef = "SUBSTITUTE(" + colRef + ", " + "\"" + qt + "\", \"" + qt + qt + "\")";

                        string valuePrefix = string.Empty;
                        string columnName = col.Name;
                        string firstPart = columnName.Substring(0, columnName.LastIndexOf(" ") + 1);
                        if (String.Compare(firstPart.Trim(), "WHERE", true) == 0)
                        {
                            valuePrefix = "\"" + col.Name + " = \" & ";
                            afterWhere = true;
                        }
                        else
                        {
                            if (afterWhere == true)
                            {
                                valuePrefix = "\"AND " + col.Name + " = \" & ";
                            }
                            else
                            {
                                valuePrefix = "\"TRUNCATE " + col.Name + ", APPEND " + col.Name + " = \" & ";
                            }
                        }
                        if (Ribbon.GetSqlDataType(col) == Properties.Settings.Default.Column_TypeDate)
                        {
                            formula += valuePrefix + "\"DATE(" + qt + "\" & " + colRef + " & \"" + qt + ", " + qt + Properties.Settings.Default.Table_ColumnFormatDate + qt + ")\"";
                        }
                        else
                        {
                            formula += valuePrefix + "\"" + qt + "\" & " + colRef + " & \"" + qt + "\"";
                        }
                    }
                }
                //replace NULL values with DQL format
                formula = "SUBSTITUTE(" + formula + ", \"'" + Properties.Settings.Default.Table_ColumnScriptNull + "', '" + Properties.Settings.Default.Table_ColumnFormatDate + "'\", \"'nulldate'\")";
                formula = "SUBSTITUTE(" + formula + ", \"'" + Properties.Settings.Default.Table_ColumnScriptNull + "'\", \"nullstring\")";
                formula = "SUBSTITUTE(" + formula + ", \"" + Properties.Settings.Default.Table_ColumnScriptNull + "\", \"nullint\")";

                string whereCheck = string.Empty;
                if (afterWhere == false)
                {
                    MessageBox.Show("This update statement must have a WHERE clause.", "No action taken.", MessageBoxButtons.OK, MessageBoxIcon.Information);
                    whereCheck = " & \" WHERE \" ";
                }
                formula = "=\"UPDATE " + tableAlias + " objects \" & " + formula + whereCheck + " & CHAR(10) & \"GO \"";
                tbl.ShowTotals = false;
                lastColumnName = sqlColName;  // maximum header characters are 255
                tbl.HeaderRowRange[lastColumnIndex].Value2 = lastColumnName;
                try
                {
                    sqlCol.DataBodyRange.SpecialCells(Excel.XlCellType.xlCellTypeVisible).Rows.Formula = formula;
                    sqlCol.Range.Columns.AutoFit();
                    sqlCol.Range.HorizontalAlignment = Excel.Constants.xlLeft;
                    sqlCol.Range.WrapText = true;
                    sqlCol.DataBodyRange.Copy();
                    Ribbon.AppVariables.FileType = "DQL";
                    Ribbon.AppVariables.ScriptRange = (string)Clipboard.GetData(DataFormats.Text);
                    Ribbon.AppVariables.ScriptRange = Ribbon.AppVariables.ScriptRange.Replace(@"""", String.Empty);
                }
                catch (System.Runtime.InteropServices.COMException)
                {
                    Ribbon.AppVariables.ScriptRange = "There was an issue creating the Excel formula." + Environment.NewLine + Environment.NewLine + "Formula: " + Environment.NewLine + formula;
                }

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
                Cursor.Current = System.Windows.Forms.Cursors.Arrow;
                if (tbl != null)
                    Marshal.ReleaseComObject(tbl);
                if (sqlCol != null)
                    Marshal.ReleaseComObject(sqlCol);
                Ribbon.OpenScriptPane();
            }
        }

        public static void DqlUpdate()
        {
            Excel.ListObject tbl = null;
            Excel.ListColumn sqlCol = null;
            try
            {
                ErrorHandler.CreateLogRecord();
                if (ErrorHandler.IsValidListObject(true) == false) { return; };
                string lastColumnName = Properties.Settings.Default.Table_ColumnTableAlias;
                string tableAlias = Properties.Settings.Default.Table_ColumnTableAlias;
                string sqlColName = string.Empty;
                int columnCount = 0;

                sqlColName = Properties.Settings.Default.Table_ColumnName;
                tbl = Globals.ThisAddIn.Application.ActiveCell.ListObject;
                int lastColumnIndex = tbl.Range.Columns.Count;
                sqlCol = tbl.ListColumns[lastColumnIndex];
                if (sqlCol.Name == sqlColName)
                {
                    lastColumnName = sqlCol.Name;
                }
                else
                {
                    sqlCol = tbl.ListColumns.Add();
                    sqlCol.Name = lastColumnName;
                    lastColumnIndex = tbl.Range.Columns.Count;
                }

                sqlCol.DataBodyRange.NumberFormat = "General";
                string formula = string.Empty;
                string qt = string.Empty;
                bool afterWhere = false;

                foreach (Excel.ListColumn col in tbl.ListColumns)
                {
                    if (col.Name.IndexOfAny(new char[] { '[', ']', '"' }) != -1)
                    {
                        MessageBox.Show("Please remove one of these incorrect characters in a column header" + Environment.NewLine + " [ " + Environment.NewLine + " ] " + Environment.NewLine + "\" " + Environment.NewLine + "Column Name: " + col.Name, "No action taken.", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                        return;
                    }
                    if (col.Name == lastColumnName | col.Range.EntireColumn.Hidden)
                    {
                        //DO NOTHING - because the column is hidden or the last column with the sql script
                    }
                    else
                    {
                        if (!string.IsNullOrEmpty(formula))
                        {
                            formula = formula + " & \" \" & ";
                        }
                        if (columnCount == 0)
                        {
                            Ribbon.AppVariables.FirstColumnName = col.Name;
                        }
                        columnCount += 1;
                        qt = Ribbon.ApplyTextQuotes(col);
                        string colRef = Ribbon.GetColumnFormat(col).ToString();
                        colRef = colRef.Replace("'", "''");
                        colRef = colRef.Replace("#", "'#");
                        colRef = "SUBSTITUTE(" + colRef + ", " + "\"" + qt + "\", \"" + qt + qt + "\")";

                        string valuePrefix = string.Empty;
                        string columnName = col.Name;
                        string firstPart = columnName.Substring(0, columnName.LastIndexOf(" ") + 1);
                        if (String.Compare(firstPart.Trim(), "WHERE", true) == 0)
                        {
                            valuePrefix = "\"" + col.Name + " = \" & ";
                            afterWhere = true;
                        }
                        else
                        {
                            if (afterWhere == true)
                            {
                                valuePrefix = "\"AND " + col.Name + " = \" & ";
                            }
                            else
                            {
                                valuePrefix = "\"SET " + col.Name + " = \" & ";
                            }
                        }
                        if (Ribbon.GetSqlDataType(col) == Properties.Settings.Default.Column_TypeDate)
                        {
                            formula += valuePrefix + "\"DATE(" + qt + "\" & " + colRef + " & \"" + qt + ", " + qt + Properties.Settings.Default.Table_ColumnFormatDate + qt + ")\"";
                        }
                        else
                        {
                            formula += valuePrefix + "\"" + qt + "\" & " + colRef + " & \"" + qt + "\"";
                        }
                    }
                }
                //replace NULL values with DQL format
                formula = "SUBSTITUTE(" + formula + ", \"'" + Properties.Settings.Default.Table_ColumnScriptNull + "', '" + Properties.Settings.Default.Table_ColumnFormatDate + "'\", \"'nulldate'\")";
                formula = "SUBSTITUTE(" + formula + ", \"'" + Properties.Settings.Default.Table_ColumnScriptNull + "'\", \"nullstring\")";
                formula = "SUBSTITUTE(" + formula + ", \"" + Properties.Settings.Default.Table_ColumnScriptNull + "\", \"nullint\")";

                string whereCheck = string.Empty;
                if (afterWhere == false)
                {
                    whereCheck = " & \" WHERE \" ";
                }
                formula = "=\"UPDATE " + tableAlias + " objects \" & " + formula + whereCheck + " & CHAR(10) & \"GO \"";
                tbl.ShowTotals = false;
                lastColumnName = sqlColName;  // maximum header characters are 255
                tbl.HeaderRowRange[lastColumnIndex].Value2 = lastColumnName;
                try
                {
                    sqlCol.DataBodyRange.SpecialCells(Excel.XlCellType.xlCellTypeVisible).Rows.Formula = formula;
                    sqlCol.Range.Columns.AutoFit();
                    sqlCol.Range.HorizontalAlignment = Excel.Constants.xlLeft;
                    sqlCol.Range.WrapText = true;
                    sqlCol.DataBodyRange.Copy();
                    Ribbon.AppVariables.FileType = "DQL";
                    Ribbon.AppVariables.ScriptRange = (string)Clipboard.GetData(DataFormats.Text);
                    Ribbon.AppVariables.ScriptRange = Ribbon.AppVariables.ScriptRange.Replace(@"""", String.Empty);
                }
                catch (System.Runtime.InteropServices.COMException)
                {
                    Ribbon.AppVariables.ScriptRange = "There was an issue creating the Excel formula." + Environment.NewLine + Environment.NewLine + "Formula: " + Environment.NewLine + formula;
                }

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
                Cursor.Current = System.Windows.Forms.Cursors.Arrow;
                if (tbl != null)
                    Marshal.ReleaseComObject(tbl);
                if (sqlCol != null)
                    Marshal.ReleaseComObject(sqlCol);
                Ribbon.OpenScriptPane();
            }
        }

        public static void DqlUpdateLocked()
        {
            Excel.ListObject tbl = null;
            Excel.ListColumn sqlCol = null;
            try
            {
                ErrorHandler.CreateLogRecord();
                if (ErrorHandler.IsValidListObject(true) == false) { return; };
                string lastColumnName = Properties.Settings.Default.Table_ColumnTableAlias;
                string tableAlias = Properties.Settings.Default.Table_ColumnTableAlias;
                string sqlColName = string.Empty;
                int columnCount = 0;

                sqlColName = Properties.Settings.Default.Table_ColumnName;
                tbl = Globals.ThisAddIn.Application.ActiveCell.ListObject;
                int lastColumnIndex = tbl.Range.Columns.Count;
                sqlCol = tbl.ListColumns[lastColumnIndex];

                if (sqlCol.Name == sqlColName)
                {
                    lastColumnName = sqlCol.Name;
                }
                else
                {
                    sqlCol = tbl.ListColumns.Add();
                    sqlCol.Name = lastColumnName;
                    lastColumnIndex = tbl.Range.Columns.Count;
                }

                sqlCol.DataBodyRange.NumberFormat = "General";
                string formula = string.Empty;
                string qt = string.Empty;
                bool afterWhere = false;
                string whereClause = string.Empty;

                foreach (Excel.ListColumn col in tbl.ListColumns)
                {
                    switch (col.Name.IndexOfAny(new char[] { '[', ']', '"' }))
                    {
                        case -1:
                            break;
                        default:
                            MessageBox.Show("Please remove one of these incorrect characters in a column header" + Environment.NewLine + " [ " + Environment.NewLine + " ] " + Environment.NewLine + "\" " + Environment.NewLine + "Column Name: " + col.Name, "No action taken.", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                            return;
                    }
                    if (col.Name == lastColumnName | col.Range.EntireColumn.Hidden)
                    {
                        //DO NOTHING - because the column is hidden or the last column with the sql script
                    }
                    else
                    {
                        if (!string.IsNullOrEmpty(formula))
                        {
                            formula = formula + " & \" \" & ";
                        }
                        if (columnCount == 0)
                        {
                            Ribbon.AppVariables.FirstColumnName = col.Name;
                        }
                        columnCount += 1;
                        qt = Ribbon.ApplyTextQuotes(col);
                        string colRef = Ribbon.GetColumnFormat(col).ToString();
                        colRef = colRef.Replace("'", "''");
                        colRef = colRef.Replace("#", "'#");
                        colRef = "SUBSTITUTE(" + colRef + ", " + "\"" + qt + "\", \"" + qt + qt + "\")";

                        string valuePrefix = string.Empty;
                        string columnName = col.Name;
                        string firstPart = columnName.Substring(0, columnName.LastIndexOf(" ") + 1);
                        if (String.Compare(firstPart.Trim(), "WHERE", true) == 0)
                        {
                            valuePrefix = "\"" + col.Name + " = \" & ";
                            afterWhere = true;
                        }
                        else
                        {
                            if (afterWhere == true)
                            {
                                valuePrefix = "\"AND " + col.Name + " = \" & ";
                            }
                            else
                            {
                                valuePrefix = "\"SET " + col.Name + " = \" & ";
                            }
                        }
                        if (Ribbon.GetSqlDataType(col) == Properties.Settings.Default.Column_TypeDate)
                        {
                            if (afterWhere == true)
                            {
                                whereClause += valuePrefix + "\"DATE(" + qt + "\" & " + colRef + " & \"" + qt + ", " + qt + Properties.Settings.Default.Table_ColumnFormatDate + qt + ")\"";

                            }
                            formula += valuePrefix + "\"DATE(" + qt + "\" & " + colRef + " & \"" + qt + ", " + qt + Properties.Settings.Default.Table_ColumnFormatDate + qt + ")\"";
                        }
                        else
                        {
                            if (afterWhere == true)
                            {
                                whereClause += valuePrefix + "\"" + qt + "\" & " + colRef + " & \"" + qt + "\"";
                            }
                            formula += valuePrefix + "\"" + qt + "\" & " + colRef + " & \"" + qt + "\"";
                        }
                    }
                }
                //replace NULL values with DQL format
                formula = "SUBSTITUTE(" + formula + ", \"'" + Properties.Settings.Default.Table_ColumnScriptNull + "', '" + Properties.Settings.Default.Table_ColumnFormatDate + "'\", \"'nulldate'\")";
                formula = "SUBSTITUTE(" + formula + ", \"'" + Properties.Settings.Default.Table_ColumnScriptNull + "'\", \"nullstring\")";
                formula = "SUBSTITUTE(" + formula + ", \"" + Properties.Settings.Default.Table_ColumnScriptNull + "\", \"nullint\")";

                string whereCheck = string.Empty;
                if (afterWhere == false)
                {
                    MessageBox.Show("This update statement must have a WHERE clause.", "No action taken.", MessageBoxButtons.OK, MessageBoxIcon.Information);
                    whereCheck = " & \" WHERE \" ";
                }
                string formulaUnlock = "\"UPDATE " + tableAlias + "(all) objects SET r_immutable_flag = 0 \" & " + whereClause + " & CHAR(10) & \"GO \"  & CHAR(10) & ";
                string formulaLock = "\"UPDATE " + tableAlias + "(all) objects SET r_immutable_flag = 1 \" & " + whereClause + " & CHAR(10) & \"GO \"";
                formula = "=" + formulaUnlock + "\"UPDATE " + tableAlias + "(all) objects \" & " + formula + whereCheck + " & CHAR(10) & \"GO \" & CHAR(10) & " + formulaLock;
                tbl.ShowTotals = false;
                lastColumnName = sqlColName;  // maximum header characters are 255
                tbl.HeaderRowRange[lastColumnIndex].Value2 = lastColumnName;
                try
                {
                    sqlCol.DataBodyRange.SpecialCells(Excel.XlCellType.xlCellTypeVisible).Rows.Formula = formula;
                    sqlCol.Range.Columns.AutoFit();
                    sqlCol.Range.HorizontalAlignment = Excel.Constants.xlLeft;
                    sqlCol.Range.WrapText = true;
                    sqlCol.DataBodyRange.Copy();
                    Ribbon.AppVariables.FileType = "DQL";
                    Ribbon.AppVariables.ScriptRange = (string)Clipboard.GetData(DataFormats.Text);
                    Ribbon.AppVariables.ScriptRange = Ribbon.AppVariables.ScriptRange.Replace(@"""", String.Empty);
                }
                catch (System.Runtime.InteropServices.COMException)
                {
                    Ribbon.AppVariables.ScriptRange = "There was an issue creating the Excel formula." + Environment.NewLine + Environment.NewLine + "Formula: " + Environment.NewLine + formula;
                }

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
                Cursor.Current = System.Windows.Forms.Cursors.Arrow;
                if (tbl != null)
                    Marshal.ReleaseComObject(tbl);
                if (sqlCol != null)
                    Marshal.ReleaseComObject(sqlCol);
                Ribbon.OpenScriptPane();
            }
        }

        public static void MarkdownTable()
        {
            Excel.ListObject tbl = null;
            Excel.ListColumn sqlCol = null;
            try
            {
                ErrorHandler.CreateLogRecord();
                if (ErrorHandler.IsValidListObject(true) == false) { return; };
                Cursor.Current = System.Windows.Forms.Cursors.WaitCursor;
                string lastColumnName = Properties.Settings.Default.Table_ColumnTableAlias;
                string tableAlias = Properties.Settings.Default.Table_ColumnTableAlias;

                string sqlColName = Properties.Settings.Default.Table_ColumnName;
                tbl = Globals.ThisAddIn.Application.ActiveCell.ListObject;
                sqlCol = tbl.ListColumns.Add();
                sqlCol.Name = lastColumnName;
                int lastColumnIndex = tbl.Range.Columns.Count;

                sqlCol.DataBodyRange.NumberFormat = "General";
                string formula = string.Empty;

                foreach (Excel.ListColumn col in tbl.ListColumns)
                {
                    if (col.Name.IndexOfAny(new char[] { '[', ']', '"' }) != -1)
                    {
                        MessageBox.Show("Please remove one of these incorrect characters in a column header" + Environment.NewLine + " [ " + Environment.NewLine + " ] " + Environment.NewLine + "\" " + Environment.NewLine + "Column Name: " + col.Name, "No action taken.", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                        return;
                    }
                    if (col.Name == lastColumnName | col.Range.EntireColumn.Hidden)
                    {
                        //DO NOTHING - because the column is hidden or the last column with the sql script
                    }
                    else
                    {
                        if (!string.IsNullOrEmpty(formula))
                        {
                            formula = formula + " & \"|\" & ";
                        }
                        formula += Ribbon.GetColumnFormat(col).ToString();
                    }
                }
                formula = "=\"" + "|" + "\" & " + formula + " & \"|\"";
                lastColumnName = sqlColName;  // maximum header characters are 255
                tbl.HeaderRowRange[lastColumnIndex].Value2 = lastColumnName;
                try
                {
                    sqlCol.DataBodyRange.SpecialCells(Excel.XlCellType.xlCellTypeVisible).Rows.Formula = formula;
                    sqlCol.Range.Columns.AutoFit();
                    sqlCol.Range.HorizontalAlignment = Excel.Constants.xlLeft;
                    sqlCol.DataBodyRange.Copy();
                    Ribbon.AppVariables.FileType = "TXT";
                    string headerColumn = Ribbon.ConcatenateColumnNames(tbl.Range, string.Empty, "|", string.Empty, string.Empty);
					string markdownHeader = ScriptGenerator.BuildMarkdownHeader(headerColumn, lastColumnIndex);
					Ribbon.AppVariables.ScriptRange = Ribbon.GetCommentHeader("Markdown table", "<!---", "--->") + markdownHeader + (string)Clipboard.GetData(DataFormats.Text);
                    Ribbon.AppVariables.ScriptRange = Ribbon.AppVariables.ScriptRange.Replace(@"""", String.Empty);
                }
                catch (System.Runtime.InteropServices.COMException)
                {
                    Ribbon.AppVariables.ScriptRange = "There was an issue creating the Excel formula." + Environment.NewLine + Environment.NewLine + "Formula: " + Environment.NewLine + formula;
                }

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
                Cursor.Current = System.Windows.Forms.Cursors.Arrow;
                if (tbl != null)
                    Marshal.ReleaseComObject(tbl);
                if (sqlCol != null)
                    Marshal.ReleaseComObject(sqlCol);
                Ribbon.OpenScriptPane();
            }

        }

        public static void HtmlTable()
        {
            Excel.ListObject tbl = null;
            Excel.ListColumn sqlCol = null;
            try
            {
                ErrorHandler.CreateLogRecord();
                if (ErrorHandler.IsValidListObject(true) == false) { return; };
                string lastColumnName = Properties.Settings.Default.Table_ColumnTableAlias;
                string tableAlias = Properties.Settings.Default.Table_ColumnTableAlias;
                string sqlColName = string.Empty;
                int columnCount = 0;

                sqlColName = Properties.Settings.Default.Table_ColumnName;
                tbl = Globals.ThisAddIn.Application.ActiveCell.ListObject;
                int lastColumnIndex = tbl.Range.Columns.Count;
                sqlCol = tbl.ListColumns[lastColumnIndex];
                if (sqlCol.Name == sqlColName)
                {
                    lastColumnName = sqlCol.Name;
                }
                else
                {
                    sqlCol = tbl.ListColumns.Add();
                    sqlCol.Name = lastColumnName;
                    lastColumnIndex = tbl.Range.Columns.Count;
                }

                sqlCol.DataBodyRange.NumberFormat = "General";
                string formula = string.Empty;
                string qt = string.Empty;

                foreach (Excel.ListColumn col in tbl.ListColumns)
                {
                    if (col.Name.IndexOfAny(new char[] { '[', ']', '"' }) != -1)
                    {
                        MessageBox.Show("Please remove one of these incorrect characters in a column header" + Environment.NewLine + " [ " + Environment.NewLine + " ] " + Environment.NewLine + "\" " + Environment.NewLine + "Column Name: " + col.Name, "No action taken.", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                        return;
                    }
                    if (col.Name == lastColumnName | col.Range.EntireColumn.Hidden)
                    {
                        //DO NOTHING - because the column is hidden or the last column with the sql script
                    }
                    else
                    {
                        if (!string.IsNullOrEmpty(formula))
                        {
                            formula = formula + " & \" \" & ";
                        }
                        if (columnCount == 0)
                        {
                            Ribbon.AppVariables.FirstColumnName = col.Name;
                        }
                        columnCount += 1;
                        qt = string.Empty; // Ribbon.ApplyTextQuotes(col);
                        string colRef = Ribbon.GetColumnFormat(col).ToString();
                        colRef = colRef.Replace("'", "''");
                        colRef = colRef.Replace("#", "'#");
                        colRef = "SUBSTITUTE(" + colRef + ", " + "\"" + qt + "\", \"" + qt + qt + "\")";

                        string valuePrefix = string.Empty;
                        string valueSuffix = string.Empty;
                        string columnName = col.Name.ToLower();
                        string firstPart = columnName.Substring(0, columnName.LastIndexOf(" ") + 1);

                        valuePrefix = " CHAR(10) & \"<td>\" & ";
                        valueSuffix = " & \"</td>\" ";
                        formula += valuePrefix + "\"" + qt + "\" & " + colRef + " & \"" + qt + "\"" + valueSuffix;
                    }
                }

                string nullValue = Properties.Settings.Default.Table_ColumnScriptNull;
                formula = "SUBSTITUTE(" + formula + ", \"'" + nullValue + "'\", \"" + nullValue + "\")";
                formula = "=\"<tr> \" & " + formula + " & CHAR(10) & \"</tr> \"";
                tbl.ShowTotals = false;
                lastColumnName = sqlColName;  // maximum header characters are 255
                tbl.HeaderRowRange[lastColumnIndex].Value2 = lastColumnName;
                try
                {
                    sqlCol.DataBodyRange.SpecialCells(Excel.XlCellType.xlCellTypeVisible).Rows.Formula = formula;
                    sqlCol.Range.Columns.AutoFit();
                    sqlCol.Range.HorizontalAlignment = Excel.Constants.xlLeft;
                    sqlCol.Range.WrapText = true;
                    sqlCol.DataBodyRange.Copy();
                    Ribbon.AppVariables.FileType = "XML";
                    Ribbon.AppVariables.ScriptRange = (string)Clipboard.GetData(DataFormats.Text);
                    Ribbon.AppVariables.ScriptRange = Ribbon.AppVariables.ScriptRange.Replace(@"""", String.Empty);
                    string htmlColumns = Ribbon.ConcatenateColumnNames(tbl.Range, "", "<th>", "</th>", Environment.NewLine);
                    string htmlHeader = ScriptGenerator.BuildHtmlTableHeader(htmlColumns);
                    Ribbon.AppVariables.ScriptRange = Ribbon.GetCommentHeader("HTML table", "<!---", "--->") + htmlHeader + Ribbon.AppVariables.ScriptRange;
                    Ribbon.AppVariables.ScriptRange = ScriptGenerator.BuildHtmlTable(Ribbon.AppVariables.ScriptRange);
                }
                catch (System.Runtime.InteropServices.COMException)
                {
                    Ribbon.AppVariables.ScriptRange = "There was an issue creating the Excel formula." + Environment.NewLine + Environment.NewLine + "Formula: " + Environment.NewLine + formula;
                }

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
                Cursor.Current = System.Windows.Forms.Cursors.Arrow;
                if (tbl != null)
                    Marshal.ReleaseComObject(tbl);
                if (sqlCol != null)
                    Marshal.ReleaseComObject(sqlCol);
                Ribbon.OpenScriptPane();
            }
        }

        public static void PlSqlCreateTable()
        {
            Excel.ListObject tbl = null;
            Excel.ListColumn sqlCol = null;
            try
            {
                ErrorHandler.CreateLogRecord();
                if (ErrorHandler.IsValidListObject(true) == false) { return; };
                string lastColumnName = Properties.Settings.Default.Table_ColumnTableAlias;
                string sqlColName = string.Empty;

                sqlColName = Properties.Settings.Default.Table_ColumnName;
                tbl = Globals.ThisAddIn.Application.ActiveCell.ListObject;
                int lastColumnIndex = tbl.Range.Columns.Count;
                sqlCol = tbl.ListColumns[lastColumnIndex];
                if (sqlCol.Name == sqlColName)
                {
                    lastColumnName = sqlCol.Name;
                }
                else
                {
                    sqlCol = tbl.ListColumns.Add();
                    sqlCol.Name = lastColumnName;
                    lastColumnIndex = tbl.Range.Columns.Count;
                }

                sqlCol.DataBodyRange.NumberFormat = "General";
                string formula = string.Empty;
                string qt = string.Empty;

                foreach (Excel.ListColumn col in tbl.ListColumns)
                {
                    if (col.Name.IndexOfAny(new char[] { '[', ']', '"' }) != -1)
                    {
                        MessageBox.Show("Please remove one of these incorrect characters in a column header" + Environment.NewLine + " [ " + Environment.NewLine + " ] " + Environment.NewLine + "\" " + Environment.NewLine + "Column Name: " + col.Name, "No action taken.", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                        return;
                    }
                    if (col.Name == lastColumnName | col.Range.EntireColumn.Hidden)
                    {
                        //DO NOTHING - because the column is hidden or the last column with the sql script
                    }
                    else
                    {
                        if (!string.IsNullOrEmpty(formula))
                        {
                            formula = formula + " & \", \" & ";
                        }
                        qt = Ribbon.ApplyTextQuotes(col);
                        string colRef = Ribbon.GetColumnFormat(col).ToString();
                        colRef = colRef.Replace("'", "''");
                        colRef = colRef.Replace("#", "'#");
                        colRef = "SUBSTITUTE(" + colRef + ", " + "\"" + qt + "\", \"" + qt + qt + "\")";
                        formula += "\"" + qt + "\" & " + colRef + " & \"" + qt + "\"";
                    }
                }
                string nullValue = Properties.Settings.Default.Table_ColumnScriptNull;
                formula = "SUBSTITUTE(" + formula + ", \"'" + nullValue + "'\", \"" + nullValue + "\")";
                string tableAlias = Properties.Settings.Default.Table_ColumnTableAlias;
                string insertPrefix = "INSERT INTO " + tableAlias + " (" + Ribbon.ConcatenateColumnNames(tbl.Range) + ") VALUES(";
                formula = "=\"" + insertPrefix + "\" & " + formula + " & \");\"";
                tbl.ShowTotals = false;
                lastColumnName = sqlColName;  // maximum header characters are 255
                tbl.HeaderRowRange[lastColumnIndex].Value2 = lastColumnName;
                string createTable = "IF EXISTS (SELECT * FROM sys.objects WHERE object_id = OBJECT_ID(N'" + tableAlias + "') AND type in (N'U'))" + Environment.NewLine + "DROP TABLE " + tableAlias + Environment.NewLine + "; " + Environment.NewLine + "CREATE TABLE " + tableAlias + " (" + tableAlias + "_ID [int] PRIMARY KEY IDENTITY(1,1) NOT NULL, " + Ribbon.ConcatenateColumnNames(tbl.Range, "", Environment.NewLine + "[", "] [varchar](max) NULL") + Environment.NewLine + ");" + Environment.NewLine;
                try
                {
                    sqlCol.DataBodyRange.SpecialCells(Excel.XlCellType.xlCellTypeVisible).Rows.Formula = formula;
                    sqlCol.Range.Columns.AutoFit();
                    sqlCol.Range.HorizontalAlignment = Excel.Constants.xlLeft;
                    sqlCol.DataBodyRange.Copy();
                    Ribbon.AppVariables.FileType = "SQL";
                    Ribbon.AppVariables.ScriptRange = createTable + (string)Clipboard.GetData(DataFormats.Text);
                    Ribbon.AppVariables.ScriptRange = Ribbon.AppVariables.ScriptRange.Replace(@"""", String.Empty);
                }
                catch (System.Runtime.InteropServices.COMException)
                {
                    Ribbon.AppVariables.ScriptRange = "There was an issue creating the Excel formula." + Environment.NewLine + Environment.NewLine + "Formula: " + Environment.NewLine + formula;
                }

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
                Cursor.Current = System.Windows.Forms.Cursors.Arrow;
                if (tbl != null)
                    Marshal.ReleaseComObject(tbl);
                if (sqlCol != null)
                    Marshal.ReleaseComObject(sqlCol);
                Ribbon.OpenScriptPane();
            }
        }

        public static void PlSqlInsertValues()
        {
            Excel.ListObject tbl = null;
            Excel.ListColumn sqlCol = null;
            try
            {
                ErrorHandler.CreateLogRecord();
                if (ErrorHandler.IsValidListObject(true) == false) { return; };
                string lastColumnName = Properties.Settings.Default.Table_ColumnTableAlias;
                string sqlColName = string.Empty;

                sqlColName = Properties.Settings.Default.Table_ColumnName;
                tbl = Globals.ThisAddIn.Application.ActiveCell.ListObject;
                int lastColumnIndex = tbl.Range.Columns.Count;
                sqlCol = tbl.ListColumns[lastColumnIndex];
                if (sqlCol.Name == sqlColName)
                {
                    lastColumnName = sqlCol.Name;
                }
                else
                {
                    sqlCol = tbl.ListColumns.Add();
                    sqlCol.Name = lastColumnName;
                    lastColumnIndex = tbl.Range.Columns.Count;
                }

                sqlCol.DataBodyRange.NumberFormat = "General";
                string formula = string.Empty;
                string qt = string.Empty;

                foreach (Excel.ListColumn col in tbl.ListColumns)
                {
                    if (col.Name.IndexOfAny(new char[] { '[', ']', '"' }) != -1)
                    {
                        MessageBox.Show("Please remove one of these incorrect characters in a column header" + Environment.NewLine + " [ " + Environment.NewLine + " ] " + Environment.NewLine + "\" " + Environment.NewLine + "Column Name: " + col.Name, "No action taken.", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                        return;
                    }
                    if (col.Name == lastColumnName | col.Range.EntireColumn.Hidden)
                    {
                        //DO NOTHING - because the column is hidden or the last column with the sql script
                    }
                    else
                    {
                        if (!string.IsNullOrEmpty(formula))
                        {
                            formula = formula + " & \", \" & ";
                        }
                        qt = Ribbon.ApplyTextQuotes(col);
                        string colRef = Ribbon.GetColumnFormat(col).ToString();
                        colRef = colRef.Replace("'", "''");
                        colRef = colRef.Replace("#", "'#");
                        colRef = "SUBSTITUTE(" + colRef + ", " + "\"" + qt + "\", \"" + qt + qt + "\")";
                        formula += "\"" + qt + "\" & " + colRef + " & \"" + qt + "\"";
                    }
                }
                string nullValue = Properties.Settings.Default.Table_ColumnScriptNull;
                formula = "SUBSTITUTE(" + formula + ", \"'" + nullValue + "'\", \"" + nullValue + "\")";
                string tableAlias = Properties.Settings.Default.Table_ColumnTableAlias;
                string insertPrefix = "INSERT INTO " + tableAlias + " (" + Ribbon.ConcatenateColumnNames(tbl.Range) + ") VALUES(";
                formula = "=\"" + insertPrefix + "\" & " + formula + " & \");\"";
                tbl.ShowTotals = false;
                lastColumnName = sqlColName;  // maximum header characters are 255
                tbl.HeaderRowRange[lastColumnIndex].Value2 = lastColumnName;
                try
                {
                    sqlCol.DataBodyRange.SpecialCells(Excel.XlCellType.xlCellTypeVisible).Rows.Formula = formula;
                    sqlCol.Range.Columns.AutoFit();
                    sqlCol.Range.HorizontalAlignment = Excel.Constants.xlLeft;
                    sqlCol.DataBodyRange.Copy();
                    Ribbon.AppVariables.FileType = "SQL";
                    Ribbon.AppVariables.ScriptRange = (string)Clipboard.GetData(DataFormats.Text);
                    Ribbon.AppVariables.ScriptRange = Ribbon.AppVariables.ScriptRange.Replace(@"""", String.Empty);
                }
                catch (System.Runtime.InteropServices.COMException)
                {
                    Ribbon.AppVariables.ScriptRange = "There was an issue creating the Excel formula." + Environment.NewLine + Environment.NewLine + "Formula: " + Environment.NewLine + formula;
                }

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
                Cursor.Current = System.Windows.Forms.Cursors.Arrow;
                if (tbl != null)
                    Marshal.ReleaseComObject(tbl);
                if (sqlCol != null)
                    Marshal.ReleaseComObject(sqlCol);
                Ribbon.OpenScriptPane();
            }
        }

        public static void PlSqlMergeValues()
        {
            Excel.ListObject tbl = null;
            Excel.ListColumn sqlCol = null;
            try
            {
                ErrorHandler.CreateLogRecord();
                if (ErrorHandler.IsValidListObject(true) == false) { return; };
                string lastColumnName = Properties.Settings.Default.Table_ColumnTableAlias;
                string sqlColName = string.Empty;
                string tableAlias = Properties.Settings.Default.Table_ColumnTableAlias;
                string tableAliasTemp = tableAlias + "_source";

                sqlColName = Properties.Settings.Default.Table_ColumnName;
                tbl = Globals.ThisAddIn.Application.ActiveCell.ListObject;
                int lastColumnIndex = tbl.Range.Columns.Count;
                sqlCol = tbl.ListColumns[lastColumnIndex];
                if (sqlCol.Name == sqlColName)
                {
                    lastColumnName = sqlCol.Name;
                }
                else
                {
                    sqlCol = tbl.ListColumns.Add();
                    sqlCol.Name = lastColumnName;
                    lastColumnIndex = tbl.Range.Columns.Count;
                }

                sqlCol.DataBodyRange.NumberFormat = "General";
                string formula = string.Empty;
                string qt = string.Empty;

                foreach (Excel.ListColumn col in tbl.ListColumns)
                {
                    if (col.Name.IndexOfAny(new char[] { '[', ']', '"' }) != -1)
                    {
                        MessageBox.Show("Please remove one of these incorrect characters in a column header" + Environment.NewLine + " [ " + Environment.NewLine + " ] " + Environment.NewLine + "\" " + Environment.NewLine + "Column Name: " + col.Name, "No action taken.", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                        return;
                    }
                    if (col.Name == lastColumnName | col.Range.EntireColumn.Hidden)
                    {
                        //DO NOTHING - because the column is hidden or the last column with the sql script
                    }
                    else
                    {
                        if (!string.IsNullOrEmpty(formula))
                        {
                            formula = formula + " & \", \" & ";
                        }
                        qt = Ribbon.ApplyTextQuotes(col);
                        string colRef = Ribbon.GetColumnFormat(col).ToString();
                        colRef = colRef.Replace("'", "''");
                        colRef = colRef.Replace("#", "'#");
                        colRef = "SUBSTITUTE(" + colRef + ", " + "\"" + qt + "\", \"" + qt + qt + "\")";
                        string dqt = "\"\"";
                        string valuePlSuffix = "& \" AS " + dqt + col.Name + dqt + "\"";
                        formula += "\"" + qt + "\" & " + colRef + " & \"" + qt + "\"" + valuePlSuffix;
                    }
                }
                string nullValue = Properties.Settings.Default.Table_ColumnScriptNull;
                formula = "SUBSTITUTE(" + formula + ", \"'" + nullValue + "'\", \"" + nullValue + "\")";
                int firstRowNbr = tbl.Range[1, 1].Row + 1; // must use the offset for the first row number
                formula = "=IF(" + (firstRowNbr).ToString() + "-ROW() = 0, \"\", \"UNION \") & " + "\"SELECT \" & " + formula + " & \" FROM DUAL\"";
                tbl.ShowTotals = false;
                lastColumnName = sqlColName;  // maximum header characters are 255
                tbl.HeaderRowRange[lastColumnIndex].Value2 = lastColumnName;
                try
                {
                    sqlCol.DataBodyRange.SpecialCells(Excel.XlCellType.xlCellTypeVisible).Rows.Formula = formula;
                    sqlCol.Range.Columns.AutoFit();
                    sqlCol.Range.HorizontalAlignment = Excel.Constants.xlLeft;
                    sqlCol.DataBodyRange.Copy();
                    Ribbon.AppVariables.FileType = "SQL";
                    Ribbon.AppVariables.ScriptRange = Ribbon.GetCommentHeader("To update, insert & delete rows");
                    Ribbon.AppVariables.ScriptRange += "BEGIN" + Environment.NewLine + Environment.NewLine;
                    Ribbon.AppVariables.ScriptRange += "WITH " + Environment.NewLine;
                    Ribbon.AppVariables.ScriptRange += tableAliasTemp + Environment.NewLine;
                    Ribbon.AppVariables.ScriptRange += "AS " + Environment.NewLine;
                    Ribbon.AppVariables.ScriptRange += "(" + Environment.NewLine;
                    Ribbon.AppVariables.ScriptRange += (string)Clipboard.GetData(DataFormats.Text);
                    Ribbon.AppVariables.ScriptRange += ") " + Environment.NewLine;
                    Ribbon.AppVariables.ScriptRange += "MERGE INTO " + tableAlias + " AS T" + Environment.NewLine;
                    Ribbon.AppVariables.ScriptRange += "USING " + tableAliasTemp + " AS S" + Environment.NewLine;
                    Ribbon.AppVariables.ScriptRange += "ON --< Update the join to the correct unique key for the table" + Environment.NewLine;
                    Ribbon.AppVariables.ScriptRange += Ribbon.ConcatenateColumnNamesJoin(tbl.Range, "T", "S", "AND") + "WHEN NOT MATCHED" + Environment.NewLine;
                    Ribbon.AppVariables.ScriptRange += "THEN INSERT" + Environment.NewLine;
                    Ribbon.AppVariables.ScriptRange += "(" + Environment.NewLine;
                    Ribbon.AppVariables.ScriptRange += Ribbon.ConcatenateColumnNames(tbl.Range, "", "[", "]") + Environment.NewLine;
                    Ribbon.AppVariables.ScriptRange += ")" + Environment.NewLine;
                    Ribbon.AppVariables.ScriptRange += "VALUES" + Environment.NewLine;
                    Ribbon.AppVariables.ScriptRange += "(" + Environment.NewLine;
                    Ribbon.AppVariables.ScriptRange += Ribbon.ConcatenateColumnNames(tbl.Range, "S", "[", "]") + Environment.NewLine;
                    Ribbon.AppVariables.ScriptRange += ")" + Environment.NewLine;
                    Ribbon.AppVariables.ScriptRange += "WHEN MATCHED" + Environment.NewLine;
                    Ribbon.AppVariables.ScriptRange += "THEN UPDATE SET" + Environment.NewLine;
                    Ribbon.AppVariables.ScriptRange += Ribbon.ConcatenateColumnNamesJoin(tbl.Range, "T", "S", ",") + "--WHEN NOT MATCHED THEN DELETE WHERE --< You may want to add a WHERE clause here" + Environment.NewLine + Environment.NewLine;
                    Ribbon.AppVariables.ScriptRange += "ROLLBACK;" + Environment.NewLine;
                    Ribbon.AppVariables.ScriptRange += "--COMMIT;" + Environment.NewLine + Environment.NewLine;
                    Ribbon.AppVariables.ScriptRange += "END;";
                }
                catch (System.Runtime.InteropServices.COMException)
                {
                    Ribbon.AppVariables.ScriptRange = "There was an issue creating the Excel formula." + Environment.NewLine + Environment.NewLine + "Formula: " + Environment.NewLine + formula;
                }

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
                Cursor.Current = System.Windows.Forms.Cursors.Arrow;
                if (tbl != null)
                    Marshal.ReleaseComObject(tbl);
                if (sqlCol != null)
                    Marshal.ReleaseComObject(sqlCol);
                Ribbon.OpenScriptPane();
            }
        }

        public static void PlSqlSelectValues()
        {
            Excel.ListObject tbl = null;
            Excel.ListColumn sqlCol = null;
            try
            {
                ErrorHandler.CreateLogRecord();
                if (ErrorHandler.IsValidListObject(true) == false) { return; };
                Cursor.Current = System.Windows.Forms.Cursors.WaitCursor;
                string lastColumnName = Properties.Settings.Default.Table_ColumnTableAlias;
                string tableAlias = Properties.Settings.Default.Table_ColumnTableAlias;
                string sqlColName = string.Empty;

                sqlColName = "SELECT " + tableAlias + ".*" + " FROM (VALUES";

                tbl = Globals.ThisAddIn.Application.ActiveCell.ListObject;
                int lastColumnIndex = tbl.Range.Columns.Count;
                sqlCol = tbl.ListColumns[lastColumnIndex];

                if (sqlCol.Name == sqlColName)
                {
                    lastColumnName = sqlCol.Name;
                }
                else
                {
                    sqlCol = tbl.ListColumns.Add();
                    sqlCol.Name = lastColumnName;
                    lastColumnIndex = tbl.Range.Columns.Count;
                }

                // Columns formatted as text will not work as formulas and the added column will copy the formatting from the previous column so ensure that the added column never has Text format...
                sqlCol.DataBodyRange.NumberFormat = "General";
                string formula = string.Empty;
                string qt = string.Empty;

                foreach (Excel.ListColumn col in tbl.ListColumns)
                {
                    if (col.Name.IndexOfAny(new char[] { '[', ']', '"' }) != -1)
                    {
                        MessageBox.Show("Please remove one of these incorrect characters in a column header" + Environment.NewLine + " [ " + Environment.NewLine + " ] " + Environment.NewLine + "\" " + Environment.NewLine + "Column Name: " + col.Name, "No action taken.", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                        return;
                    }
                    if (col.Name == lastColumnName | col.Range.EntireColumn.Hidden)
                    //if (col.Name != lastColumnName | col.Range.EntireColumn.Hidden == false)
                    {
                        //DO NOTHING - because the column is hidden or the last column with the sql script
                    }
                    else
                    {
                        if (!string.IsNullOrEmpty(formula))
                        {
                            formula = formula + " & \", \" & ";
                        }
                        qt = Ribbon.ApplyTextQuotes(col);
                        string colRef = Ribbon.GetColumnFormat(col).ToString();
                        colRef = colRef.Replace("'", "''");
                        colRef = colRef.Replace("#", "'#");
                        colRef = "SUBSTITUTE(" + colRef + ", " + "\"" + qt + "\", \"" + qt + qt + "\")";
                        formula += "\"" + qt + "\" & " + colRef + " & \"" + qt + "\"";
                    }
                }
                string nullValue = Properties.Settings.Default.Table_ColumnScriptNull;
                formula = "SUBSTITUTE(" + formula + ", \"'" + nullValue + "'\", \"" + nullValue + "\")";
                int firstRowNbr = tbl.Range[1, 1].Row + 1; // must use the offset for the first row number
                formula = "=IF(" + (firstRowNbr).ToString() + "-ROW() = 0, \" \", \",\") & " + "\" ( \" & " + formula + " & \")\"";
                lastColumnName = sqlColName;  // maximum header characters are 255
                tbl.HeaderRowRange[lastColumnIndex].Value2 = lastColumnName;
                tbl.ShowTotals = true;
                string totalsColumnValue = ") " + tableAlias + " (" + Ribbon.ConcatenateColumnNames(tbl.Range, "", "[", "]") + ") ";
                tbl.TotalsRowRange[lastColumnIndex].Value2 = totalsColumnValue; // totals row has a maximum limit of 32,767 characters
                try
                {
                    sqlCol.DataBodyRange.SpecialCells(Excel.XlCellType.xlCellTypeVisible).Rows.Formula = formula;
                    sqlCol.Range.Columns.AutoFit();
                    sqlCol.Range.HorizontalAlignment = Excel.Constants.xlLeft;
                    sqlCol.Range.Copy();
                    Ribbon.AppVariables.FileType = "SQL";
                    Ribbon.AppVariables.ScriptRange = (string)Clipboard.GetData(DataFormats.Text);
                    Ribbon.AppVariables.ScriptRange = Ribbon.AppVariables.ScriptRange.Replace(@"""", String.Empty);
                }
                catch (System.Runtime.InteropServices.COMException)
                {
                    Ribbon.AppVariables.ScriptRange = "There was an issue creating the Excel formula." + Environment.NewLine + Environment.NewLine + "Formula: " + Environment.NewLine + formula;
                }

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
                Cursor.Current = System.Windows.Forms.Cursors.Arrow;
                if (tbl != null)
                    Marshal.ReleaseComObject(tbl);
                if (sqlCol != null)
                    Marshal.ReleaseComObject(sqlCol);
                Ribbon.OpenScriptPane();
            }
        }

        public static void PlSqlSelectUnion()
        {
            Excel.ListObject tbl = null;
            Excel.ListColumn sqlCol = null;
            try
            {
                ErrorHandler.CreateLogRecord();
                if (ErrorHandler.IsValidListObject(true) == false) { return; };
                string lastColumnName = Properties.Settings.Default.Table_ColumnTableAlias;
                string sqlColName = string.Empty;

                sqlColName = Properties.Settings.Default.Table_ColumnName;
                tbl = Globals.ThisAddIn.Application.ActiveCell.ListObject;
                int lastColumnIndex = tbl.Range.Columns.Count;
                sqlCol = tbl.ListColumns[lastColumnIndex];
                if (sqlCol.Name == sqlColName)
                {
                    lastColumnName = sqlCol.Name;
                }
                else
                {
                    sqlCol = tbl.ListColumns.Add();
                    sqlCol.Name = lastColumnName;
                    lastColumnIndex = tbl.Range.Columns.Count;
                }

                sqlCol.DataBodyRange.NumberFormat = "General";
                string formula = string.Empty;
                string qt = string.Empty;

                foreach (Excel.ListColumn col in tbl.ListColumns)
                {
                    if (col.Name.IndexOfAny(new char[] { '[', ']', '"' }) != -1)
                    {
                        MessageBox.Show("Please remove one of these incorrect characters in a column header" + Environment.NewLine + " [ " + Environment.NewLine + " ] " + Environment.NewLine + "\" " + Environment.NewLine + "Column Name: " + col.Name, "No action taken.", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                        return;
                    }
                    if (col.Name == lastColumnName | col.Range.EntireColumn.Hidden)
                    {
                        //DO NOTHING - because the column is hidden or the last column with the sql script
                    }
                    else
                    {
                        if (!string.IsNullOrEmpty(formula))
                        {
                            formula = formula + " & \", \" & ";
                        }
                        qt = Ribbon.ApplyTextQuotes(col);
                        string colRef = Ribbon.GetColumnFormat(col).ToString();
                        colRef = colRef.Replace("'", "''");
                        colRef = colRef.Replace("#", "'#");
                        colRef = "SUBSTITUTE(" + colRef + ", " + "\"" + qt + "\", \"" + qt + qt + "\")";
                        string dqt = "\"\"";
                        string valuePlSuffix = "& \" AS " + dqt + col.Name + dqt + "\"";
                        formula += "\"" + qt + "\" & " + colRef + " & \"" + qt + "\"" + valuePlSuffix;
                    }
                }
                string nullValue = Properties.Settings.Default.Table_ColumnScriptNull;
                formula = "SUBSTITUTE(" + formula + ", \"'" + nullValue + "'\", \"" + nullValue + "\")";
                int firstRowNbr = tbl.Range[1, 1].Row + 1; // must use the offset for the first row number
                formula = "=IF(" + (firstRowNbr).ToString() + "-ROW() = 0, \"\", \"UNION \") & " + "\"SELECT \" & " + formula + " & \" FROM DUAL\"";
                tbl.ShowTotals = false;
                lastColumnName = sqlColName;  // maximum header characters are 255
                tbl.HeaderRowRange[lastColumnIndex].Value2 = lastColumnName;
                try
                {
                    sqlCol.DataBodyRange.SpecialCells(Excel.XlCellType.xlCellTypeVisible).Rows.Formula = formula;
                    sqlCol.Range.Columns.AutoFit();
                    sqlCol.Range.HorizontalAlignment = Excel.Constants.xlLeft;
                    sqlCol.DataBodyRange.Copy();
                    Ribbon.AppVariables.FileType = "SQL";
                    Ribbon.AppVariables.ScriptRange = Ribbon.GetCommentHeader("To select values with a union operator");
                    Ribbon.AppVariables.ScriptRange += (string)Clipboard.GetData(DataFormats.Text);

                }
                catch (System.Runtime.InteropServices.COMException)
                {
                    Ribbon.AppVariables.ScriptRange = "There was an issue creating the Excel formula." + Environment.NewLine + Environment.NewLine + "Formula: " + Environment.NewLine + formula;
                }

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
                Cursor.Current = System.Windows.Forms.Cursors.Arrow;
                if (tbl != null)
                    Marshal.ReleaseComObject(tbl);
                if (sqlCol != null)
                    Marshal.ReleaseComObject(sqlCol);
                Ribbon.OpenScriptPane();
            }
        }

        public static void PlSqlUpdateValues()
        {
            Excel.ListObject tbl = null;
            Excel.ListColumn sqlCol = null;
            try
            {
                ErrorHandler.CreateLogRecord();
                if (ErrorHandler.IsValidListObject(true) == false) { return; };
                string lastColumnName = Properties.Settings.Default.Table_ColumnTableAlias;
                string tableAlias = Properties.Settings.Default.Table_ColumnTableAlias;
                string sqlColName = string.Empty;
                int columnCount = 0;

                sqlColName = Properties.Settings.Default.Table_ColumnName;
                tbl = Globals.ThisAddIn.Application.ActiveCell.ListObject;
                int lastColumnIndex = tbl.Range.Columns.Count;
                sqlCol = tbl.ListColumns[lastColumnIndex];
                if (sqlCol.Name == sqlColName)
                {
                    lastColumnName = sqlCol.Name;
                }
                else
                {
                    sqlCol = tbl.ListColumns.Add();
                    sqlCol.Name = lastColumnName;
                    lastColumnIndex = tbl.Range.Columns.Count;
                }

                sqlCol.DataBodyRange.NumberFormat = "General";
                string formula = string.Empty;
                string qt = string.Empty;
                bool afterWhere = false;

                foreach (Excel.ListColumn col in tbl.ListColumns)
                {
                    if (col.Name.IndexOfAny(new char[] { '[', ']', '"' }) != -1)
                    {
                        MessageBox.Show("Please remove one of these incorrect characters in a column header" + Environment.NewLine + " [ " + Environment.NewLine + " ] " + Environment.NewLine + "\" " + Environment.NewLine + "Column Name: " + col.Name, "No action taken.", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                        return;
                    }
                    if (col.Name == lastColumnName | col.Range.EntireColumn.Hidden)
                    {
                        //DO NOTHING - because the column is hidden or the last column with the sql script
                    }
                    else
                    {
                        if (!string.IsNullOrEmpty(formula))
                        {
                            formula = formula + " & \" \" & ";
                        }
                        if (columnCount == 0)
                        {
                            Ribbon.AppVariables.FirstColumnName = col.Name;
                        }
                        columnCount += 1;
                        qt = Ribbon.ApplyTextQuotes(col);
                        string colRef = Ribbon.GetColumnFormat(col).ToString();
                        colRef = colRef.Replace("'", "''");
                        colRef = colRef.Replace("#", "'#");
                        colRef = "SUBSTITUTE(" + colRef + ", " + "\"" + qt + "\", \"" + qt + qt + "\")";

                        string valuePrefix = string.Empty;
                        string columnName = col.Name;
                        string firstPart = columnName.Substring(0, columnName.LastIndexOf(" ") + 1);
                        if (String.Compare(firstPart.Trim(), "WHERE", true) == 0)
                        {
                            string firstWhereColumn = col.Name;
                            firstWhereColumn = System.Text.RegularExpressions.Regex.Replace(firstWhereColumn, "where ", "", System.Text.RegularExpressions.RegexOptions.IgnoreCase);
                            firstWhereColumn = firstWhereColumn.Trim();
                            valuePrefix = "\"WHERE " + firstWhereColumn + " = \" & ";
                            afterWhere = true;
                        }
                        else
                        {
                            if (afterWhere == true)
                            {
                                valuePrefix = "\"AND " + col.Name + " = \" & ";
                            }
                            else
                            {
                                string useComma = string.Empty;
                                if (columnCount != 1)
                                {
                                    useComma = ",";
                                }
                                valuePrefix = "\"" + useComma + " " + col.Name + " = \" & ";
                            }
                        }
                        if (Ribbon.GetSqlDataType(col) == Properties.Settings.Default.Column_TypeDate)
                        {
                            formula += valuePrefix + "\"DATE(" + qt + "\" & " + colRef + " & \"" + qt + ", " + qt + Properties.Settings.Default.Table_ColumnFormatDate + qt + ")\"";
                        }
                        else
                        {
                            formula += valuePrefix + "\"" + qt + "\" & " + colRef + " & \"" + qt + "\"";
                        }
                    }
                }

                string whereCheck = string.Empty;
                if (afterWhere == false)
                {
                    whereCheck = " & \" WHERE \" ";
                }
                string nullValue = Properties.Settings.Default.Table_ColumnScriptNull;
                formula = "SUBSTITUTE(" + formula + ", \"'" + nullValue + "'\", \"" + nullValue + "\")";
                formula = "=\"UPDATE " + tableAlias + " SET \" & " + formula + whereCheck + " & CHAR(10) & \"GO \"";
                tbl.ShowTotals = false;
                lastColumnName = sqlColName;  // maximum header characters are 255
                tbl.HeaderRowRange[lastColumnIndex].Value2 = lastColumnName;
                try
                {
                    sqlCol.DataBodyRange.SpecialCells(Excel.XlCellType.xlCellTypeVisible).Rows.Formula = formula;
                    sqlCol.Range.Columns.AutoFit();
                    sqlCol.Range.HorizontalAlignment = Excel.Constants.xlLeft;
                    sqlCol.Range.WrapText = true;
                    sqlCol.DataBodyRange.Copy();
                    Ribbon.AppVariables.FileType = "SQL";
                    Ribbon.AppVariables.ScriptRange = (string)Clipboard.GetData(DataFormats.Text);
                    Ribbon.AppVariables.ScriptRange = Ribbon.AppVariables.ScriptRange.Replace(@"""", String.Empty);
                }
                catch (System.Runtime.InteropServices.COMException)
                {
                    Ribbon.AppVariables.ScriptRange = "There was an issue creating the Excel formula." + Environment.NewLine + Environment.NewLine + "Formula: " + Environment.NewLine + formula;
                }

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
                Cursor.Current = System.Windows.Forms.Cursors.Arrow;
                if (tbl != null)
                    Marshal.ReleaseComObject(tbl);
                if (sqlCol != null)
                    Marshal.ReleaseComObject(sqlCol);
                Ribbon.OpenScriptPane();
            }
        }

        public static void TSqlCreateTable()
        {
            Excel.ListObject tbl = null;
            Excel.ListColumn sqlCol = null;
            try
            {
                ErrorHandler.CreateLogRecord();
                if (ErrorHandler.IsValidListObject(true) == false) { return; };
                string lastColumnName = Properties.Settings.Default.Table_ColumnTableAlias;
                string sqlColName = string.Empty;

                sqlColName = Properties.Settings.Default.Table_ColumnName;
                tbl = Globals.ThisAddIn.Application.ActiveCell.ListObject;
                int lastColumnIndex = tbl.Range.Columns.Count;
                sqlCol = tbl.ListColumns[lastColumnIndex];
                if (sqlCol.Name == sqlColName)
                {
                    lastColumnName = sqlCol.Name;
                }
                else
                {
                    sqlCol = tbl.ListColumns.Add();
                    sqlCol.Name = lastColumnName;
                    lastColumnIndex = tbl.Range.Columns.Count;
                }

                sqlCol.DataBodyRange.NumberFormat = "General";
                string formula = string.Empty;
                string qt = string.Empty;

                foreach (Excel.ListColumn col in tbl.ListColumns)
                {
                    if (col.Name.IndexOfAny(new char[] { '[', ']', '"' }) != -1)
                    {
                        MessageBox.Show("Please remove one of these incorrect characters in a column header" + Environment.NewLine + " [ " + Environment.NewLine + " ] " + Environment.NewLine + "\" " + Environment.NewLine + "Column Name: " + col.Name, "No action taken.", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                        return;
                    }
                    if (col.Name == lastColumnName | col.Range.EntireColumn.Hidden)
                    {
                        //DO NOTHING - because the column is hidden or the last column with the sql script
                    }
                    else
                    {
                        if (!string.IsNullOrEmpty(formula))
                        {
                            formula = formula + " & \", \" & ";
                        }
                        qt = Ribbon.ApplyTextQuotes(col);
                        string colRef = Ribbon.GetColumnFormat(col).ToString();
                        colRef = colRef.Replace("'", "''");
                        colRef = colRef.Replace("#", "'#");
                        colRef = "SUBSTITUTE(" + colRef + ", " + "\"" + qt + "\", \"" + qt + qt + "\")";
                        formula += "\"" + qt + "\" & " + colRef + " & \"" + qt + "\"";
                    }
                }
                string nullValue = Properties.Settings.Default.Table_ColumnScriptNull;
                formula = "SUBSTITUTE(" + formula + ", \"'" + nullValue + "'\", \"" + nullValue + "\")";
                string tableAlias = Properties.Settings.Default.Table_ColumnTableAlias;
                string insertPrefix = "INSERT INTO " + tableAlias + " (" + Ribbon.ConcatenateColumnNames(tbl.Range, "", "[", "]") + ") VALUES(";
                formula = "=\"" + insertPrefix + "\" & " + formula + " & \");\"";
                tbl.ShowTotals = false;
                lastColumnName = sqlColName;  // maximum header characters are 255
                tbl.HeaderRowRange[lastColumnIndex].Value2 = lastColumnName;
                try
                {
                    sqlCol.DataBodyRange.SpecialCells(Excel.XlCellType.xlCellTypeVisible).Rows.Formula = formula;
                    sqlCol.Range.Columns.AutoFit();
                    sqlCol.Range.HorizontalAlignment = Excel.Constants.xlLeft;
                    sqlCol.DataBodyRange.Copy();
                    Ribbon.AppVariables.FileType = "SQL";
                    Ribbon.AppVariables.ScriptRange = Ribbon.GetCommentHeader("To create and insert records");
                    Ribbon.AppVariables.ScriptRange += "IF EXISTS(SELECT * FROM [sys].[objects] WHERE [object_id]=OBJECT_ID(N'" + tableAlias + "') AND [TYPE]=N'U')" + Environment.NewLine;
                    Ribbon.AppVariables.ScriptRange += "DROP TABLE " + tableAlias + Environment.NewLine;
                    Ribbon.AppVariables.ScriptRange +=  "; " + Environment.NewLine + Environment.NewLine;
                    Ribbon.AppVariables.ScriptRange += "CREATE TABLE " + tableAlias + Environment.NewLine;
                    Ribbon.AppVariables.ScriptRange += "(" + Environment.NewLine;
                    Ribbon.AppVariables.ScriptRange += "  [" + tableAlias + "_ID] [int] PRIMARY KEY IDENTITY(1,1) NOT NULL" + Ribbon.ConcatenateColumnNames(tbl.Range, "", Environment.NewLine + ", [", "] [varchar](max) NULL", "") + Environment.NewLine;
                    Ribbon.AppVariables.ScriptRange += ");" + Environment.NewLine + Environment.NewLine;
                    Ribbon.AppVariables.ScriptRange += (string)Clipboard.GetData(DataFormats.Text);
                    Ribbon.AppVariables.ScriptRange = Ribbon.AppVariables.ScriptRange.Replace(@"""", String.Empty);
                }
                catch (System.Runtime.InteropServices.COMException)
                {
                    Ribbon.AppVariables.ScriptRange = "There was an issue creating the Excel formula." + Environment.NewLine + Environment.NewLine + "Formula: " + Environment.NewLine + formula;
                }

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
                Cursor.Current = System.Windows.Forms.Cursors.Arrow;
                if (tbl != null)
                    Marshal.ReleaseComObject(tbl);
                if (sqlCol != null)
                    Marshal.ReleaseComObject(sqlCol);
                Ribbon.OpenScriptPane();
            }
        }

        public static void TSqlInsertValues()
        {
            Excel.ListObject tbl = null;
            Excel.ListColumn sqlCol = null;
            try
            {
                ErrorHandler.CreateLogRecord();
                if (ErrorHandler.IsValidListObject(true) == false) { return; };
                string lastColumnName = Properties.Settings.Default.Table_ColumnTableAlias;
                string sqlColName = string.Empty;

                sqlColName = Properties.Settings.Default.Table_ColumnName;
                tbl = Globals.ThisAddIn.Application.ActiveCell.ListObject;
                int lastColumnIndex = tbl.Range.Columns.Count;
                sqlCol = tbl.ListColumns[lastColumnIndex];
                if (sqlCol.Name == sqlColName)
                {
                    lastColumnName = sqlCol.Name;
                }
                else
                {
                    sqlCol = tbl.ListColumns.Add();
                    sqlCol.Name = lastColumnName;
                    lastColumnIndex = tbl.Range.Columns.Count;
                }

                sqlCol.DataBodyRange.NumberFormat = "General";
                string formula = string.Empty;
                string qt = string.Empty;

                foreach (Excel.ListColumn col in tbl.ListColumns)
                {
                    if (col.Name.IndexOfAny(new char[] { '[', ']', '"' }) != -1)
                    {
                        MessageBox.Show("Please remove one of these incorrect characters in a column header" + Environment.NewLine + " [ " + Environment.NewLine + " ] " + Environment.NewLine + "\" " + Environment.NewLine + "Column Name: " + col.Name, "No action taken.", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                        return;
                    }
                    if (col.Name == lastColumnName | col.Range.EntireColumn.Hidden)
                    {
                        //DO NOTHING - because the column is hidden or the last column with the sql script
                    }
                    else
                    {
                        if (!string.IsNullOrEmpty(formula))
                        {
                            formula = formula + " & \", \" & ";
                        }
                        qt = Ribbon.ApplyTextQuotes(col);
                        string colRef = Ribbon.GetColumnFormat(col).ToString();
                        colRef = colRef.Replace("'", "''");
                        colRef = colRef.Replace("#", "'#");
                        colRef = "SUBSTITUTE(" + colRef + ", " + "\"" + qt + "\", \"" + qt + qt + "\")";
                        formula += "\"" + qt + "\" & " + colRef + " & \"" + qt + "\"";
                    }
                }
                string nullValue = Properties.Settings.Default.Table_ColumnScriptNull;
                formula = "SUBSTITUTE(" + formula + ", \"'" + nullValue + "'\", \"" + nullValue + "\")";
                string tableAlias = Properties.Settings.Default.Table_ColumnTableAlias;
                string insertPrefix = "INSERT INTO " + tableAlias + " (" + Ribbon.ConcatenateColumnNames(tbl.Range) + ") VALUES(";
                formula = "=\"" + insertPrefix + "\" & " + formula + " & \");\"";
                tbl.ShowTotals = false;
                lastColumnName = sqlColName;  // maximum header characters are 255
                tbl.HeaderRowRange[lastColumnIndex].Value2 = lastColumnName;
                try
                {
                    sqlCol.DataBodyRange.SpecialCells(Excel.XlCellType.xlCellTypeVisible).Rows.Formula = formula;
                    sqlCol.Range.Columns.AutoFit();
                    sqlCol.Range.HorizontalAlignment = Excel.Constants.xlLeft;
                    sqlCol.DataBodyRange.Copy();
                    Ribbon.AppVariables.FileType = "SQL";
                    Ribbon.AppVariables.ScriptRange = (string)Clipboard.GetData(DataFormats.Text);
                    Ribbon.AppVariables.ScriptRange = Ribbon.GetCommentHeader("To insert records") + Ribbon.AppVariables.ScriptRange.Replace(@"""", String.Empty);
                }
                catch (System.Runtime.InteropServices.COMException)
                {
                    Ribbon.AppVariables.ScriptRange = "There was an issue creating the Excel formula." + Environment.NewLine + Environment.NewLine + "Formula: " + Environment.NewLine + formula;
                }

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
                Cursor.Current = System.Windows.Forms.Cursors.Arrow;
                if (tbl != null)
                    Marshal.ReleaseComObject(tbl);
                if (sqlCol != null)
                    Marshal.ReleaseComObject(sqlCol);
                Ribbon.OpenScriptPane();
            }
        }

        public static void TSqlMergeValues()
        {
            Excel.ListObject tbl = null;
            Excel.ListColumn sqlCol = null;
            try
            {
                ErrorHandler.CreateLogRecord();
                if (ErrorHandler.IsValidListObject(true) == false) { return; };
                Cursor.Current = System.Windows.Forms.Cursors.WaitCursor;
                string lastColumnName = Properties.Settings.Default.Table_ColumnTableAlias;
                string tableAlias = Properties.Settings.Default.Table_ColumnTableAlias;
                string tableAliasTemp = tableAlias + "_source";
                string sqlColName = string.Empty;

                sqlColName = "SELECT " + tableAliasTemp + ".*" + " FROM (VALUES";

                tbl = Globals.ThisAddIn.Application.ActiveCell.ListObject;
                int lastColumnIndex = tbl.Range.Columns.Count;
                sqlCol = tbl.ListColumns[lastColumnIndex];

                if (sqlCol.Name == sqlColName)
                {
                    lastColumnName = sqlCol.Name;
                }
                else
                {
                    sqlCol = tbl.ListColumns.Add();
                    sqlCol.Name = lastColumnName;
                    lastColumnIndex = tbl.Range.Columns.Count;
                }

                // Columns formatted as text will not work as formulas and the added column will copy the formatting from the previous column so ensure that the added column never has Text format...
                sqlCol.DataBodyRange.NumberFormat = "General";
                string formula = string.Empty;
                string qt = string.Empty;

                foreach (Excel.ListColumn col in tbl.ListColumns)
                {
                    if (col.Name.IndexOfAny(new char[] { '[', ']', '"' }) != -1)
                    {
                        MessageBox.Show("Please remove one of these incorrect characters in a column header" + Environment.NewLine + " [ " + Environment.NewLine + " ] " + Environment.NewLine + "\" " + Environment.NewLine + "Column Name: " + col.Name, "No action taken.", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                        return;
                    }
                    if (col.Name == lastColumnName | col.Range.EntireColumn.Hidden)
                    //if (col.Name != lastColumnName | col.Range.EntireColumn.Hidden == false)
                    {
                        //DO NOTHING - because the column is hidden or the last column with the sql script
                    }
                    else
                    {
                        if (!string.IsNullOrEmpty(formula))
                        {
                            formula = formula + " & \", \" & ";
                        }
                        qt = Ribbon.ApplyTextQuotes(col);
                        string colRef = Ribbon.GetColumnFormat(col).ToString();
                        colRef = colRef.Replace("'", "''");
                        colRef = colRef.Replace("#", "'#");
                        colRef = "SUBSTITUTE(" + colRef + ", " + "\"" + qt + "\", \"" + qt + qt + "\")";
                        formula += "\"" + qt + "\" & " + colRef + " & \"" + qt + "\"";
                    }
                }
                string nullValue = Properties.Settings.Default.Table_ColumnScriptNull;
                formula = "SUBSTITUTE(" + formula + ", \"'" + nullValue + "'\", \"" + nullValue + "\")";
                int firstRowNbr = tbl.Range[1, 1].Row + 1; // must use the offset for the first row number
                formula = "=IF(" + (firstRowNbr).ToString() + "-ROW() = 0, \" \", \",\") & " + "\" ( \" & " + formula + " & \")\"";
                lastColumnName = sqlColName;  // maximum header characters are 255
                tbl.HeaderRowRange[lastColumnIndex].Value2 = lastColumnName;
                tbl.ShowTotals = true;
                string totalsColumnValue = ") " + tableAliasTemp + " (" + Ribbon.ConcatenateColumnNames(tbl.Range, "", "[", "]") + ") ";
                tbl.TotalsRowRange[lastColumnIndex].Value2 = totalsColumnValue; // totals row has a maximum limit of 32,767 characters
                try
                {
                    sqlCol.DataBodyRange.SpecialCells(Excel.XlCellType.xlCellTypeVisible).Rows.Formula = formula;
                    sqlCol.Range.Columns.AutoFit();
                    sqlCol.Range.HorizontalAlignment = Excel.Constants.xlLeft;
                    sqlCol.Range.Copy();
					Ribbon.AppVariables.FileType = "SQL";
                    Ribbon.AppVariables.ScriptRange = Ribbon.GetCommentHeader("To update, insert & delete rows");
                    Ribbon.AppVariables.ScriptRange += "SET XACT_ABORT ON;" + Environment.NewLine;
                    Ribbon.AppVariables.ScriptRange += "BEGIN TRANSACTION;" + Environment.NewLine + Environment.NewLine;
                    Ribbon.AppVariables.ScriptRange += "WITH " + Environment.NewLine;
                    Ribbon.AppVariables.ScriptRange += tableAliasTemp + Environment.NewLine;
                    Ribbon.AppVariables.ScriptRange += "AS " + Environment.NewLine;
                    Ribbon.AppVariables.ScriptRange += "(" + Environment.NewLine;
                    Ribbon.AppVariables.ScriptRange += (string)Clipboard.GetData(DataFormats.Text);
                    Ribbon.AppVariables.ScriptRange += ") " + Environment.NewLine;
                    Ribbon.AppVariables.ScriptRange += "MERGE " + tableAlias + " AS T" + Environment.NewLine;
                    Ribbon.AppVariables.ScriptRange += "USING " + tableAliasTemp + " AS S" + Environment.NewLine;
                    Ribbon.AppVariables.ScriptRange += "ON --< Update the join to the correct unique key for the table" + Environment.NewLine;
                    Ribbon.AppVariables.ScriptRange += Ribbon.ConcatenateColumnNamesJoin(tbl.Range, "T", "S", "AND ") + "WHEN NOT MATCHED BY TARGET" + Environment.NewLine;
                    Ribbon.AppVariables.ScriptRange += "THEN INSERT" + Environment.NewLine;
                    Ribbon.AppVariables.ScriptRange += "(" + Environment.NewLine;
                    Ribbon.AppVariables.ScriptRange += "   " + Ribbon.ConcatenateColumnNames(tbl.Range, "", "[", "]") + Environment.NewLine;
                    Ribbon.AppVariables.ScriptRange += ")" + Environment.NewLine;
                    Ribbon.AppVariables.ScriptRange += "VALUES" + Environment.NewLine;
                    Ribbon.AppVariables.ScriptRange += "(" + Environment.NewLine;
                    Ribbon.AppVariables.ScriptRange += "   " + Ribbon.ConcatenateColumnNames(tbl.Range, "S", "[", "]") + Environment.NewLine;
                    Ribbon.AppVariables.ScriptRange += ")" + Environment.NewLine;
                    Ribbon.AppVariables.ScriptRange += "WHEN MATCHED" + Environment.NewLine;
                    Ribbon.AppVariables.ScriptRange += "THEN UPDATE SET" + Environment.NewLine;
                    Ribbon.AppVariables.ScriptRange += Ribbon.ConcatenateColumnNamesJoin(tbl.Range, "T", "S", ", ") + "--WHEN NOT MATCHED BY SOURCE --< You may want to add a WHERE clause here" + Environment.NewLine;
                    Ribbon.AppVariables.ScriptRange += "--THEN DELETE" + Environment.NewLine;
                    Ribbon.AppVariables.ScriptRange += "OUTPUT @@SERVERNAME AS [Server Name], DB_NAME() AS [Database Name], $action, inserted.*, deleted.*;" + Environment.NewLine + Environment.NewLine;
                    Ribbon.AppVariables.ScriptRange += "ROLLBACK TRANSACTION;" + Environment.NewLine;
                    Ribbon.AppVariables.ScriptRange += "--COMMIT TRANSACTION;" + Environment.NewLine + Environment.NewLine;
                    Ribbon.AppVariables.ScriptRange += "GO";
                    Ribbon.AppVariables.ScriptRange = Ribbon.AppVariables.ScriptRange.Replace(@"""", String.Empty);

                }
                catch (System.Runtime.InteropServices.COMException)
                {
                    Ribbon.AppVariables.ScriptRange = "There was an issue creating the Excel formula." + Environment.NewLine + Environment.NewLine + "Formula: " + Environment.NewLine + formula;
                }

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
                Cursor.Current = System.Windows.Forms.Cursors.Arrow;
                if (tbl != null)
                    Marshal.ReleaseComObject(tbl);
                if (sqlCol != null)
                    Marshal.ReleaseComObject(sqlCol);
                Ribbon.OpenScriptPane();
            }
        }

        public static void TSqlSelectUnion()
        {
            Excel.ListObject tbl = null;
            Excel.ListColumn sqlCol = null;
            try
            {
                ErrorHandler.CreateLogRecord();
                if (ErrorHandler.IsValidListObject(true) == false) { return; };
                string lastColumnName = Properties.Settings.Default.Table_ColumnTableAlias;
                string sqlColName = string.Empty;
                sqlColName = Properties.Settings.Default.Table_ColumnName;

                tbl = Globals.ThisAddIn.Application.ActiveCell.ListObject;
                int lastColumnIndex = tbl.Range.Columns.Count;
                sqlCol = tbl.ListColumns[lastColumnIndex];
                if (sqlCol.Name == sqlColName)
                {
                    lastColumnName = sqlCol.Name;
                }
                else
                {
                    sqlCol = tbl.ListColumns.Add();
                    sqlCol.Name = lastColumnName;
                    lastColumnIndex = tbl.Range.Columns.Count;
                }

                // Columns formatted as text will not work as formulas and the added column will copy the formatting from the previous column so ensure that the added column never has Text format...
                sqlCol.DataBodyRange.NumberFormat = "General";
                string formula = string.Empty;
                string qt = string.Empty;

                foreach (Excel.ListColumn col in tbl.ListColumns)
                {
                    if (col.Name.IndexOfAny(new char[] { '[', ']', '"' }) != -1)
                    {
                        MessageBox.Show("Please remove one of these incorrect characters in a column header" + Environment.NewLine + " [ " + Environment.NewLine + " ] " + Environment.NewLine + "\" " + Environment.NewLine + "Column Name: " + col.Name, "No action taken.", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                        return;
                    }
                    if (col.Name == lastColumnName | col.Range.EntireColumn.Hidden)
                    //if (col.Name != lastColumnName | col.Range.EntireColumn.Hidden == false)
                    {
                        //DO NOTHING - because the column is hidden or the last column with the sql script
                    }
                    else
                    {
                        if (!string.IsNullOrEmpty(formula))
                        {
                            formula = formula + " & \", \" & ";
                        }
                        qt = Ribbon.ApplyTextQuotes(col);
                        string colRef = Ribbon.GetColumnFormat(col).ToString();
                        colRef = colRef.Replace("'", "''");
                        colRef = colRef.Replace("#", "'#");
                        colRef = "SUBSTITUTE(" + colRef + ", " + "\"" + qt + "\", \"" + qt + qt + "\")";
                        string valueTsuffix = "& \" AS [" + col.Name + "] \"";
                        formula += "\"" + qt + "\" & " + colRef + " & \"" + qt + "\"" + valueTsuffix;
                    }
                }
                string nullValue = Properties.Settings.Default.Table_ColumnScriptNull;
                formula = "SUBSTITUTE(" + formula + ", \"'" + nullValue + "'\", \"" + nullValue + "\")";
                int firstRowNbr = tbl.Range[1, 1].Row + 1; // must use the offset for the first row number
                formula = "=IF(" + (firstRowNbr).ToString() + "-ROW() = 0, \"\", \"UNION \") & " + "\"SELECT \" & " + formula + " & \" \"";
                tbl.ShowTotals = false;
                lastColumnName = sqlColName;  // maximum header characters are 255
                tbl.HeaderRowRange[lastColumnIndex].Value2 = lastColumnName;
                try
                {
                    sqlCol.DataBodyRange.SpecialCells(Excel.XlCellType.xlCellTypeVisible).Rows.Formula = formula;
                    sqlCol.Range.Columns.AutoFit();
                    sqlCol.Range.HorizontalAlignment = Excel.Constants.xlLeft;
                    sqlCol.DataBodyRange.Copy();
                    Ribbon.AppVariables.FileType = "SQL";
                    Ribbon.AppVariables.ScriptRange = (string)Clipboard.GetData(DataFormats.Text);
                    Ribbon.AppVariables.ScriptRange = Ribbon.GetCommentHeader("To select values with a union operator") + Ribbon.AppVariables.ScriptRange.Replace(@"""", String.Empty);
                }
                catch (System.Runtime.InteropServices.COMException)
                {
                    Ribbon.AppVariables.ScriptRange = "There was an issue creating the Excel formula." + Environment.NewLine + Environment.NewLine + "Formula: " + Environment.NewLine + formula;
                }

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
                Cursor.Current = System.Windows.Forms.Cursors.Arrow;
                if (tbl != null)
                    Marshal.ReleaseComObject(tbl);
                if (sqlCol != null)
                    Marshal.ReleaseComObject(sqlCol);
                Ribbon.OpenScriptPane();
            }
        }

        public static void TSqlSelectValues()
        {
            Excel.ListObject tbl = null;
            Excel.ListColumn sqlCol = null;
            try
            {
                ErrorHandler.CreateLogRecord();
                if (ErrorHandler.IsValidListObject(true) == false) { return; };
                Cursor.Current = System.Windows.Forms.Cursors.WaitCursor;
                string lastColumnName = Properties.Settings.Default.Table_ColumnTableAlias;
                string tableAlias = Properties.Settings.Default.Table_ColumnTableAlias;
                string sqlColName = string.Empty;

                sqlColName = "SELECT " + tableAlias + ".*" + " FROM (VALUES";

                tbl = Globals.ThisAddIn.Application.ActiveCell.ListObject;
                int lastColumnIndex = tbl.Range.Columns.Count;
                sqlCol = tbl.ListColumns[lastColumnIndex];

                if (sqlCol.Name == sqlColName)
                {
                    lastColumnName = sqlCol.Name;
                }
                else
                {
                    sqlCol = tbl.ListColumns.Add();
                    sqlCol.Name = lastColumnName;
                    lastColumnIndex = tbl.Range.Columns.Count;
                }

                // Columns formatted as text will not work as formulas and the added column will copy the formatting from the previous column so ensure that the added column never has Text format...
                sqlCol.DataBodyRange.NumberFormat = "General";
                string formula = string.Empty;
                string qt = string.Empty;

                foreach (Excel.ListColumn col in tbl.ListColumns)
                {
                    if (col.Name.IndexOfAny(new char[] { '[', ']', '"' }) != -1)
                    {
                        MessageBox.Show("Please remove one of these incorrect characters in a column header" + Environment.NewLine + " [ " + Environment.NewLine + " ] " + Environment.NewLine + "\" " + Environment.NewLine + "Column Name: " + col.Name, "No action taken.", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                        return;
                    }
                    if (col.Name == lastColumnName | col.Range.EntireColumn.Hidden)
                    //if (col.Name != lastColumnName | col.Range.EntireColumn.Hidden == false)
                    {
                        //DO NOTHING - because the column is hidden or the last column with the sql script
                    }
                    else
                    {
                        if (!string.IsNullOrEmpty(formula))
                        {
                            formula = formula + " & \", \" & ";
                        }
                        qt = Ribbon.ApplyTextQuotes(col);
                        string colRef = Ribbon.GetColumnFormat(col).ToString();
                        colRef = colRef.Replace("'", "''");
                        colRef = colRef.Replace("#", "'#");
                        colRef = "SUBSTITUTE(" + colRef + ", " + "\"" + qt + "\", \"" + qt + qt + "\")";
                        formula += "\"" + qt + "\" & " + colRef + " & \"" + qt + "\"";
                    }
                }
                string nullValue = Properties.Settings.Default.Table_ColumnScriptNull;
                formula = "SUBSTITUTE(" + formula + ", \"'" + nullValue + "'\", \"" + nullValue + "\")";
                int firstRowNbr = tbl.Range[1, 1].Row + 1; // must use the offset for the first row number
                formula = "=IF(" + (firstRowNbr).ToString() + "-ROW() = 0, \" \", \",\") & " + "\" ( \" & " + formula + " & \")\"";
                lastColumnName = sqlColName;  // maximum header characters are 255
                tbl.HeaderRowRange[lastColumnIndex].Value2 = lastColumnName;
                tbl.ShowTotals = true;
                string totalsColumnValue = ") " + tableAlias + " (" + Ribbon.ConcatenateColumnNames(tbl.Range, "", "[", "]") + ") ";
                tbl.TotalsRowRange[lastColumnIndex].Value2 = totalsColumnValue; // totals row has a maximum limit of 32,767 characters
                try
                {
                    sqlCol.DataBodyRange.SpecialCells(Excel.XlCellType.xlCellTypeVisible).Rows.Formula = formula;
                    sqlCol.Range.Columns.AutoFit();
                    sqlCol.Range.HorizontalAlignment = Excel.Constants.xlLeft;
                    sqlCol.Range.Copy();
                    Ribbon.AppVariables.FileType = "SQL";
                    Ribbon.AppVariables.ScriptRange = (string)Clipboard.GetData(DataFormats.Text);
                    Ribbon.AppVariables.ScriptRange = Ribbon.GetCommentHeader("To select values") + Ribbon.AppVariables.ScriptRange.Replace(@"""", String.Empty);
                }
                catch (System.Runtime.InteropServices.COMException)
                {
                    Ribbon.AppVariables.ScriptRange = "There was an issue creating the Excel formula." + Environment.NewLine + Environment.NewLine + "Formula: " + Environment.NewLine + formula;
                }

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
                Cursor.Current = System.Windows.Forms.Cursors.Arrow;
                if (tbl != null)
                    Marshal.ReleaseComObject(tbl);
                if (sqlCol != null)
                    Marshal.ReleaseComObject(sqlCol);
                Ribbon.OpenScriptPane();
            }
        }

        public static void TSqlUpdateValues()
        {
            Excel.ListObject tbl = null;
            Excel.ListColumn sqlCol = null;
            try
            {
                ErrorHandler.CreateLogRecord();
                if (ErrorHandler.IsValidListObject(true) == false) { return; };
                string lastColumnName = Properties.Settings.Default.Table_ColumnTableAlias;
                string tableAlias = Properties.Settings.Default.Table_ColumnTableAlias;
                string sqlColName = string.Empty;
                int columnCount = 0;

                sqlColName = Properties.Settings.Default.Table_ColumnName;
                tbl = Globals.ThisAddIn.Application.ActiveCell.ListObject;
                int lastColumnIndex = tbl.Range.Columns.Count;
                sqlCol = tbl.ListColumns[lastColumnIndex];
                if (sqlCol.Name == sqlColName)
                {
                    lastColumnName = sqlCol.Name;
                }
                else
                {
                    sqlCol = tbl.ListColumns.Add();
                    sqlCol.Name = lastColumnName;
                    lastColumnIndex = tbl.Range.Columns.Count;
                }

                sqlCol.DataBodyRange.NumberFormat = "General";
                string formula = string.Empty;
                string qt = string.Empty;
                bool afterWhere = false;

                foreach (Excel.ListColumn col in tbl.ListColumns)
                {
                    if (col.Name.IndexOfAny(new char[] { '[', ']', '"' }) != -1)
                    {
                        MessageBox.Show("Please remove one of these incorrect characters in a column header" + Environment.NewLine + " [ " + Environment.NewLine + " ] " + Environment.NewLine + "\" " + Environment.NewLine + "Column Name: " + col.Name, "No action taken.", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                        return;
                    }
                    if (col.Name == lastColumnName | col.Range.EntireColumn.Hidden)
                    {
                        //DO NOTHING - because the column is hidden or the last column with the sql script
                    }
                    else
                    {
                        if (!string.IsNullOrEmpty(formula))
                        {
                            formula = formula + " & \" \" & ";
                        }
                        if (columnCount == 0)
                        {
                            Ribbon.AppVariables.FirstColumnName = col.Name;
                        }
                        columnCount += 1;
                        qt = Ribbon.ApplyTextQuotes(col);
                        string colRef = Ribbon.GetColumnFormat(col).ToString();
                        colRef = colRef.Replace("'", "''");
                        colRef = colRef.Replace("#", "'#");
                        colRef = "SUBSTITUTE(" + colRef + ", " + "\"" + qt + "\", \"" + qt + qt + "\")";

                        string valuePrefix = string.Empty;
                        string columnName = col.Name;
                        string firstPart = columnName.Substring(0, columnName.LastIndexOf(" ") + 1);
                        if (String.Compare(firstPart.Trim(), "WHERE", true) == 0)
                        {
                            string firstWhereColumn = col.Name;
                            firstWhereColumn = System.Text.RegularExpressions.Regex.Replace(firstWhereColumn, "where ", "", System.Text.RegularExpressions.RegexOptions.IgnoreCase);
                            firstWhereColumn = firstWhereColumn.Trim();
                            valuePrefix = "\"WHERE [" + firstWhereColumn + "] = \" & ";
                            afterWhere = true;
                        }
                        else
                        {
                            if (afterWhere == true)
                            {
                                valuePrefix = "\"AND [" + col.Name + "] = \" & ";
                            }
                            else
                            {
                                string useComma = string.Empty;
                                if (columnCount != 1)
                                {
                                    useComma = ",";
                                }
                                valuePrefix = "\"" + useComma + " [" + col.Name + "] = \" & ";
                            }
                        }
                        if (Ribbon.GetSqlDataType(col) == Properties.Settings.Default.Column_TypeDate)
                        {
                            formula += valuePrefix + "\"DATE(" + qt + "\" & " + colRef + " & \"" + qt + ", " + qt + Properties.Settings.Default.Table_ColumnFormatDate + qt + ")\"";
                        }
                        else
                        {
                            formula += valuePrefix + "\"" + qt + "\" & " + colRef + " & \"" + qt + "\"";
                        }
                    }
                }

                string whereCheck = string.Empty;
                if (afterWhere == false)
                {
                    whereCheck = " & \" WHERE \" ";
                }
                string nullValue = Properties.Settings.Default.Table_ColumnScriptNull;
                formula = "SUBSTITUTE(" + formula + ", \"'" + nullValue + "'\", \"" + nullValue + "\")";
                formula = "=\"UPDATE " + tableAlias + " SET\" & " + formula + whereCheck + " & CHAR(10) & \"GO \"";
                tbl.ShowTotals = false;
                lastColumnName = sqlColName;  // maximum header characters are 255
                tbl.HeaderRowRange[lastColumnIndex].Value2 = lastColumnName;
                try
                {
                    sqlCol.DataBodyRange.SpecialCells(Excel.XlCellType.xlCellTypeVisible).Rows.Formula = formula;
                    sqlCol.Range.Columns.AutoFit();
                    sqlCol.Range.HorizontalAlignment = Excel.Constants.xlLeft;
                    sqlCol.Range.WrapText = true;
                    sqlCol.DataBodyRange.Copy();
                    Ribbon.AppVariables.FileType = "SQL";
                    Ribbon.AppVariables.ScriptRange = (string)Clipboard.GetData(DataFormats.Text);
                    Ribbon.AppVariables.ScriptRange = Ribbon.GetCommentHeader("To update records") + Ribbon.AppVariables.ScriptRange.Replace(@"""", String.Empty);
                }
                catch (System.Runtime.InteropServices.COMException)
                {
                    Ribbon.AppVariables.ScriptRange = "There was an issue creating the Excel formula." + Environment.NewLine + Environment.NewLine + "Formula: " + Environment.NewLine + formula;
                }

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
                Cursor.Current = System.Windows.Forms.Cursors.Arrow;
                if (tbl != null)
                    Marshal.ReleaseComObject(tbl);
                if (sqlCol != null)
                    Marshal.ReleaseComObject(sqlCol);
                Ribbon.OpenScriptPane();
            }
        }

        public static void XmlValues()
        {
            Excel.ListObject tbl = null;
            Excel.ListColumn sqlCol = null;
            try
            {
                ErrorHandler.CreateLogRecord();
                if (ErrorHandler.IsValidListObject(true) == false) { return; };
                string lastColumnName = Properties.Settings.Default.Table_ColumnTableAlias;
                string tableAlias = Properties.Settings.Default.Table_ColumnTableAlias;
                string sqlColName = string.Empty;
                int columnCount = 0;

                sqlColName = Properties.Settings.Default.Table_ColumnName;
                tbl = Globals.ThisAddIn.Application.ActiveCell.ListObject;
                int lastColumnIndex = tbl.Range.Columns.Count;
                sqlCol = tbl.ListColumns[lastColumnIndex];
                if (sqlCol.Name == sqlColName)
                {
                    lastColumnName = sqlCol.Name;
                }
                else
                {
                    sqlCol = tbl.ListColumns.Add();
                    sqlCol.Name = lastColumnName;
                    lastColumnIndex = tbl.Range.Columns.Count;
                }

                sqlCol.DataBodyRange.NumberFormat = "General";
                string formula = string.Empty;
                string qt = string.Empty;

                foreach (Excel.ListColumn col in tbl.ListColumns)
                {
                    if (col.Name.IndexOfAny(new char[] { '[', ']', '"' }) != -1)
                    {
                        MessageBox.Show("Please remove one of these incorrect characters in a column header" + Environment.NewLine + " [ " + Environment.NewLine + " ] " + Environment.NewLine + "\" " + Environment.NewLine + "Column Name: " + col.Name, "No action taken.", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                        return;
                    }
                    if (col.Name == lastColumnName | col.Range.EntireColumn.Hidden)
                    {
                        //DO NOTHING - because the column is hidden or the last column with the sql script
                    }
                    else
                    {
                        if (!string.IsNullOrEmpty(formula))
                        {
                            formula = formula + " & \" \" & ";
                        }
                        if (columnCount == 0)
                        {
                            Ribbon.AppVariables.FirstColumnName = col.Name;
                        }
                        columnCount += 1;
                        qt = Ribbon.ApplyTextQuotes(col);
                        string colRef = Ribbon.GetColumnFormat(col).ToString();
                        colRef = colRef.Replace("'", "''");
                        colRef = colRef.Replace("#", "'#");
                        colRef = "SUBSTITUTE(" + colRef + ", " + "\"" + qt + "\", \"" + qt + qt + "\")";

                        string valuePrefix = string.Empty;
                        string valueSuffix = string.Empty;
                        string columnName = col.Name.ToLower();
                        string firstPart = columnName.Substring(0, columnName.LastIndexOf(" ") + 1);

                        valuePrefix = " CHAR(10) & \"<" + columnName + ">\" & ";
                        valueSuffix = " & \"</" + columnName + ">\" ";
                        formula += valuePrefix + "\"" + qt + "\" & " + colRef + " & \"" + qt + "\"" + valueSuffix;
                    }
                }

                string nullValue = Properties.Settings.Default.Table_ColumnScriptNull;
                formula = "SUBSTITUTE(" + formula + ", \"'" + nullValue + "'\", \"" + nullValue + "\")";
                formula = "=\"<row> \" & " + formula + " & CHAR(10) & \"</row> \"";
                tbl.ShowTotals = false;
                lastColumnName = sqlColName;  // maximum header characters are 255
                tbl.HeaderRowRange[lastColumnIndex].Value2 = lastColumnName;
                try
                {
                    sqlCol.DataBodyRange.SpecialCells(Excel.XlCellType.xlCellTypeVisible).Rows.Formula = formula;
                    sqlCol.Range.Columns.AutoFit();
                    sqlCol.Range.HorizontalAlignment = Excel.Constants.xlLeft;
                    sqlCol.Range.WrapText = true;
                    sqlCol.DataBodyRange.Copy();
                    Ribbon.AppVariables.FileType = "XML";
                    Ribbon.AppVariables.ScriptRange = (string)Clipboard.GetData(DataFormats.Text);
                    Ribbon.AppVariables.ScriptRange = Ribbon.GetCommentHeader("XML table", "<!---", "--->") + Ribbon.AppVariables.ScriptRange.Replace(@"""", String.Empty);
                }
                catch (System.Runtime.InteropServices.COMException)
                {
                    Ribbon.AppVariables.ScriptRange = ScriptGenerator.BuildFormulaErrorMessage(formula);
                }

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
                Cursor.Current = System.Windows.Forms.Cursors.Arrow;
                if (tbl != null)
                    Marshal.ReleaseComObject(tbl);
                if (sqlCol != null)
                    Marshal.ReleaseComObject(sqlCol);
                Ribbon.OpenScriptPane();
            }
        }

    }

    internal static class ScriptGenerator
    {
        public static string BuildCommentHeader(string purposeLine = "", string prefix = "/*", string suffix = "*/", bool singleLineComments = false)
        {
            string noteLine = string.Concat("Generated from ", AssemblyInfo.Title, " ", AssemblyInfo.FileVersion, "  ", DateTime.Now.ToString("yyyy.MM.dd HH.mm.ss"));
            string dividerLine = string.Concat(System.Linq.Enumerable.Repeat("-", 75));
            string linePrefix = singleLineComments ? prefix : string.Empty;
            System.Text.StringBuilder header = new System.Text.StringBuilder()
                .Append(prefix).Append(dividerLine).Append(Environment.NewLine)
                .Append(linePrefix).Append(" Purpose:  ").Append(purposeLine).Append(Environment.NewLine)
                .Append(linePrefix).Append(" Note:     ").Append(noteLine).Append(Environment.NewLine)
                .Append(linePrefix).Append(" Author:   ").Append(Environment.UserName).Append(Environment.NewLine)
                .Append(linePrefix).Append(" Created:  ").Append(DateTime.Now.ToString("dd-MMM-yyyy")).Append(Environment.NewLine)
                .Append(linePrefix).Append(dividerLine).Append(suffix).Append(Environment.NewLine).Append(Environment.NewLine);
            return header.ToString();
        }

        public static string BuildFormulaErrorMessage(string formula)
        {
            return "There was an issue creating the Excel formula." + Environment.NewLine + Environment.NewLine +
                "Formula: " + Environment.NewLine + formula;
        }

        public static string BuildMarkdownHeader(string columnNames, int columnCount)
        {
            string separator = "|:" + new string('-', 10);
            string headerLine = new System.Text.StringBuilder(separator.Length * columnCount)
                .Insert(0, separator, columnCount)
                .ToString()
                .Substring(0, (separator.Length * columnCount) - (separator.Length - 1));
            return columnNames + "|" + Environment.NewLine + headerLine + Environment.NewLine;
        }

        public static string BuildHtmlTableHeader(string columnNames)
        {
            return "<table>" + Environment.NewLine + "<tr>" + Environment.NewLine + columnNames +
                Environment.NewLine + "</tr>" + Environment.NewLine;
        }

        public static string BuildHtmlTable(string generatedRows)
        {
            return generatedRows + "</table>";
        }
    }
}
