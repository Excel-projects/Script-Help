using System;
using System.Windows.Forms;
using System.Runtime.InteropServices;
using Excel = Microsoft.Office.Interop.Excel;

namespace ScriptHelp.Scripts
{
    partial class Formula
    {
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
					string markdownHeader = ScriptGenerationHelpers.BuildMarkdownHeader(headerColumn, lastColumnIndex);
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
                    string htmlHeader = ScriptGenerationHelpers.BuildHtmlTableHeader(htmlColumns);
                    Ribbon.AppVariables.ScriptRange = Ribbon.GetCommentHeader("HTML table", "<!---", "--->") + htmlHeader + Ribbon.AppVariables.ScriptRange;
                    Ribbon.AppVariables.ScriptRange = ScriptGenerationHelpers.BuildHtmlTable(Ribbon.AppVariables.ScriptRange);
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
                    Ribbon.AppVariables.ScriptRange = ScriptGenerationHelpers.BuildFormulaErrorMessage(formula);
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
}
