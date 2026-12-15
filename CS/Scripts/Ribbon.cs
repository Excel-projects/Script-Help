using ScriptHelp.TaskPane;
using System;
using System.IO;
using System.Net;
using System.Reflection;
using System.Runtime.InteropServices;
using System.Windows.Forms;
using Excel = Microsoft.Office.Interop.Excel;
using Office = Microsoft.Office.Core;

namespace ScriptHelp.Scripts
{
    [ComVisible(true)]
    public class Ribbon : Office.IRibbonExtensibility
    {
        private Office.IRibbonUI ribbon;
        public static Ribbon ribbonref;

        public static class AppVariables
        {

            public static string ScriptRange { get; set; }
            public static string FileType { get; set; }
            public static string TableName { get; set; }
            public static string FirstColumnName { get; set; }
            public static string ControlLabel { get; set; }

        }

        #region | Task Panes |

        public TaskPane.Settings mySettings;
        public static TaskPane.Script myScript;
        public TaskPane.TableData myTableData;
        public TaskPane.GraphData myGraphData;
        public Microsoft.Office.Tools.CustomTaskPane myTaskPaneSettings;
        public static Microsoft.Office.Tools.CustomTaskPane myTaskPaneScript;
        public Microsoft.Office.Tools.CustomTaskPane myTaskPaneTableData;
        public Microsoft.Office.Tools.CustomTaskPane myTaskPaneGraphData;
        public Microsoft.Office.Tools.CustomTaskPane myTaskPaneWorksheetList;
        public TaskPane.WorksheetList myWorksheetList;

        #endregion

        #region | Ribbon Events |

        public Ribbon()
        {
        }

        public string GetCustomUI(string ribbonID)
        {
            return GetResourceText("ScriptHelp.Ribbon.xml");
        }

        private static string GetResourceText(string resourceName)
        {
            Assembly asm = Assembly.GetExecutingAssembly();
            string[] resourceNames = asm.GetManifestResourceNames();
            for (int i = 0; i < resourceNames.Length; ++i)
            {
                if (string.Compare(resourceName, resourceNames[i], StringComparison.OrdinalIgnoreCase) == 0)
                {
                    using (StreamReader resourceReader = new StreamReader(asm.GetManifestResourceStream(resourceNames[i])))
                    {
                        if (resourceReader != null)
                        {
                            return resourceReader.ReadToEnd();
                        }
                    }
                }
            }
            return null;
        }

        public void Ribbon_Load(Office.IRibbonUI ribbonUI)
        {
            try
            {
                this.ribbon = ribbonUI;
                ribbonref = this;
                ThisAddIn.e_ribbon = ribbonUI;
                AssemblyInfo.SetAddRemoveProgramsIcon("ExcelAddin.ico");
                AssemblyInfo.SetAssemblyFolderVersion();
                ErrorHandler.SetLogPath();
                ErrorHandler.CreateLogRecord();
                Data.Initialize();

            }
            catch (Exception ex)
            {
                ErrorHandler.DisplayMessage(ex);
            }
        }

        public System.Drawing.Bitmap GetButtonImage(Office.IRibbonControl control)
        {
            try
            {
                switch (control.Id)
                {
                    case "btnScriptTypeDqlAppend":
                    case "btnScriptTypeDqlAppendLocked":
                    case "btnScriptTypeDqlCreate":
                    case "btnScriptTypeDqlTruncateAppend":
                    case "btnScriptTypeDqlUpdate":
                    case "btnScriptTypeDqlUpdateLocked":
                    case "btn1ScriptTypeDqlAppend":
                    case "btn1ScriptTypeDqlAppendLocked":
                    case "btn1ScriptTypeDqlCreate":
                    case "btn1ScriptTypeDqlTruncateAppend":
                    case "btn1ScriptTypeDqlUpdate":
                    case "btn1ScriptTypeDqlUpdateLocked":
                        return Properties.Resources.ScriptTypeDql;
                    case "btnScriptTypeTSqlCreateTable":
                    case "btnScriptTypeTSqlInsertValues":
                    case "btnScriptTypeTSqlMergeValues":
                    case "btnScriptTypeTSqlSelectValues":
                    case "btnScriptTypeTSqlSelectUnion":
                    case "btnScriptTypeTSqlUpdateValues":
                    case "btn1ScriptTypeTSqlCreateTable":
                    case "btn1ScriptTypeTSqlInsertValues":
                    case "btn1ScriptTypeTSqlMergeValues":
                    case "btn1ScriptTypeTSqlSelectValues":
                    case "btn1ScriptTypeTSqlSelectUnion":
                    case "btn1ScriptTypeTSqlUpdateValues":
                        return Properties.Resources.ScriptTypeTSql;
                    case "btnScriptTypePlSqlCreateTable":
                    case "btnScriptTypePlSqlInsertValues":
                    case "btnScriptTypePlSqlMergeValues":
                    case "btnScriptTypePlSqlSelectValues":
                    case "btnScriptTypePlSqlSelectUnion":
                    case "btnScriptTypePlSqlUpdateValues":
                    case "btn1ScriptTypePlSqlCreateTable":
                    case "btn1ScriptTypePlSqlInsertValues":
                    case "btn1ScriptTypePlSqlMergeValues":
                    case "btn1ScriptTypePlSqlSelectValues":
                    case "btn1ScriptTypePlSqlSelectUnion":
                    case "btn1ScriptTypePlSqlUpdateValues":
                        return Properties.Resources.ScriptTypePlSql;
                    case "btnScriptTypeMarkdownTable":
                    case "btn1ScriptTypeMarkdownTable":
                    case "btnScriptTypeHtmlTable":
                    case "btnScriptTypeXmlValues":
                    case "btn1ScriptTypeHtmlTable":
                    case "btn1ScriptTypeXmlValues":
                    case "btnScriptDaxDataTable":
                    case "btn1ScriptDaxDataTable":
                        return Properties.Resources.ScriptTypeCode;
                    case "btn1Start":
                        return Properties.Resources.Play;
                    default:
                        return null;
                }
            }
            catch (Exception ex)
            {
                ErrorHandler.DisplayMessage(ex);
                return null;
            }
        }

        public bool GetEnabled(Office.IRibbonControl control)
        {
            try
            {
                switch (control.Id)
                {
                    case "btnCopyVisibleCells":
                    case "btnCleanData":
                    case "btnZeroToNull":
                    case "btnFormatDateColumns":
                    case "btnFormatTimeColumns":
                    case "btnClearInteriorColor":
                    case "btnAddScriptColumn":
                        return ErrorHandler.IsEnabled(false);
                    default:
                        return false;
                }
            }
            catch (Exception ex)
            {
                ErrorHandler.DisplayMessage(ex);
                return false;
            }
        }

        public string GetLabelText(Office.IRibbonControl control)
        {
            try
            {
                switch (control.Id)
                {
                    case "tabScriptHelp":
                        String Title = AssemblyInfo.Title;
                        if (Application.ProductVersion.Substring(0, 2) == "15") //for Excel 2013
                        {
                            return Title.ToUpper();
                        }
                        else
                        {
                            return Title;
                        }
                    case "txtCopyright":
                        return "© " + AssemblyInfo.Copyright;
                    case "txtDescription":
                        return AssemblyInfo.Title.Replace("&", "&&") + " " + AssemblyInfo.AssemblyVersion;
                    case "txtReleaseDate":
                        DateTime dteCreateDate = Properties.Settings.Default.App_ReleaseDate;
                        return dteCreateDate.ToString("dd-MMM-yyyy hh:mm tt");
                    case "btnScriptTypeDqlAppend":
                    case "btn1ScriptTypeDqlAppend":
                        return "DQL Append";
                    case "btnScriptTypeDqlAppendLocked":
                    case "btn1ScriptTypeDqlAppendLocked":
                        return "DQL Append/Locked";
                    case "btnScriptTypeDqlCreate":
                    case "btn1ScriptTypeDqlCreate":
                        return "DQL Create";
                    case "btnScriptTypeDqlTruncateAppend":
                    case "btn1ScriptTypeDqlTruncateAppend":
                        return "DQL Truncate/Append";
                    case "btnScriptTypeDqlUpdate":
                    case "btn1ScriptTypeDqlUpdate":
                        return "DQL Update";
                    case "btnScriptTypeDqlUpdateLocked":
                    case "btn1ScriptTypeDqlUpdateLocked":
                        return "DQL Update/Locked";
                    case "btnScriptTypeMarkdownTable":
                    case "btn1ScriptTypeMarkdownTable":
                        return "Markdown Table";
                    case "btnScriptTypeHtmlTable":
                    case "btn1ScriptTypeHtmlTable":
                        return "HTML Table";
                    case "btnScriptTypePlSqlCreateTable":
                    case "btn1ScriptTypePlSqlCreateTable":
                        return "PL/SQL Create Table";
                    case "btnScriptTypePlSqlInsertValues":
                    case "btn1ScriptTypePlSqlInsertValues":
                        return "PL/SQL Insert Values";
                    case "btnScriptTypePlSqlMergeValues":
                    case "btn1ScriptTypePlSqlMergeValues":
                        return "PL/SQL Merge Values";
                    case "btnScriptTypePlSqlSelectValues":
                    case "btn1ScriptTypePlSqlSelectValues":
                        return "PL/SQL Select Values";
                    case "btnScriptTypePlSqlSelectUnion":
                    case "btn1ScriptTypePlSqlSelectUnion":
                        return "PL/SQL Select Union";
                    case "btnScriptTypePlSqlUpdateValues":
                    case "btn1ScriptTypePlSqlUpdateValues":
                        return "PL/SQL Update Values";
                    case "btnScriptTypeTSqlCreateTable":
                    case "btn1ScriptTypeTSqlCreateTable":
                        return "T-SQL Create Table";
                    case "btnScriptTypeTSqlInsertValues":
                    case "btn1ScriptTypeTSqlInsertValues":
                        return "T-SQL Insert Values";
                    case "btnScriptTypeTSqlMergeValues":
                    case "btn1ScriptTypeTSqlMergeValues":
                        return "T-SQL Merge Values";
                    case "btnScriptTypeTSqlSelectValues":
                    case "btn1ScriptTypeTSqlSelectValues":
                        return "T-SQL Select Values";
                    case "btnScriptTypeTSqlSelectUnion":
                    case "btn1ScriptTypeTSqlSelectUnion":
                        return "T-SQL Select Union";
                    case "btnScriptTypeTSqlUpdateValues":
                    case "btn1ScriptTypeTSqlUpdateValues":
                        return "T-SQL Update Values";
                    case "btnScriptTypeXmlValues":
                    case "btn1ScriptTypeXmlValues":
                        return "XML Values";
                    case "btnScriptDaxDataTable":
                    case "btn1ScriptDaxDataTable":
                        return "DAX Data Table";
                    default:
                        return string.Empty;
                }
            }
            catch (Exception ex)
            {
                ErrorHandler.DisplayMessage(ex);
                return string.Empty;
            }
        }

        public int GetItemCount(Office.IRibbonControl control)
        {
            try
            {
                switch (control.Id)
                {
                    case "cboFormatDate":
                        return Data.GetTable("DateFormat").DefaultView.Count;
                    case "cboFormatTime":
                        return Data.GetTable("TimeFormat").DefaultView.Count;
                    case "cboTableAlias":
                        return Data.GetTable("TableAlias").DefaultView.Count;
                    default:
                        return 0;
                }
            }
            catch (Exception ex)
            {
                ErrorHandler.DisplayMessage(ex);
                return 0;
            }
        }

        public string GetItemLabel(Office.IRibbonControl control, int index)
        {
            try
            {
                switch (control.Id)
                {
                    case "cboFormatDate":
                        return UpdateDateFormatComboBoxSource(index);
                    case "cboFormatTime":
                        return UpdateTimeFormatComboBoxSource(index);
                    case "cboTableAlias":
                        return UpdateTableAliasComboBoxSource(index);
                    default:
                        return string.Empty;
                }
            }
            catch (Exception ex)
            {
                ErrorHandler.DisplayMessage(ex);
                return string.Empty;
            }
        }

        public string GetText(Office.IRibbonControl control)
        {
            try
            {
                switch (control.Id)
                {
                    case "cboFormatDate":
                        return Properties.Settings.Default.Table_ColumnFormatDate;
                    case "cboFormatTime":
                        return Properties.Settings.Default.Table_ColumnFormatTime;
                    case "cboTableAlias":
                        return Properties.Settings.Default.Table_ColumnTableAlias;
                    case "txtColumnSeparateValuesDelimiter":
                        return Properties.Settings.Default.Table_ColumnSeparateValuesDelimiter.ToString();
                    case "txtBlankValuesReplacement":
                        return Properties.Settings.Default.Table_ColumnScriptNull;
                    default:
                        return string.Empty;
                }
            }
            catch (Exception ex)
            {
                ErrorHandler.DisplayMessage(ex);
                return string.Empty;
            }
        }

        public bool GetPressed(Office.IRibbonControl control)
        {
            try
            {
                switch (control.Id)
                {

                    case "chkBackstageTsql":
                        return Properties.Settings.Default.Visible_mnuScriptType_TSQL;
                    case "chkBackstagePlsql":
                        return Properties.Settings.Default.Visible_mnuScriptType_PLSQL;
                    case "chkBackstageDql":
                        return Properties.Settings.Default.Visible_mnuScriptType_DQL;
                    case "chkBackstageCode":
                        return Properties.Settings.Default.Visible_mnuScriptType_Code;
                    default:
                        return true;
                }

            }
            catch (Exception)
            {
                return true;
                //ErrorHandler.DisplayMessage(ex);
            }

        }

        public bool GetVisible(Office.IRibbonControl control)
        {
            try
            {
                switch (control.Id)
                {
                    case "grpClipboard":
                        return Properties.Settings.Default.Visible_grpClipboard;
                    case "grpSheetOptions":
                        return Properties.Settings.Default.Visible_grpSheetOptions;
                    case "grpAnnotation":
                        return Properties.Settings.Default.Visible_grpAnnotation;
                    case "btnScriptTypeTSqlCreateTable":
                    case "btnScriptTypeTSqlInsertValues":
                    case "btnScriptTypeTSqlMergeValues":
                    case "btnScriptTypeTSqlSelectValues":
                    case "btnScriptTypeTSqlSelectUnion":
                    case "btnScriptTypeTSqlUpdateValues":
                    case "btn1ScriptTypeTSqlCreateTable":
                    case "btn1ScriptTypeTSqlInsertValues":
                    case "btn1ScriptTypeTSqlMergeValues":
                    case "btn1ScriptTypeTSqlSelectValues":
                    case "btn1ScriptTypeTSqlSelectUnion":
                    case "btn1ScriptTypeTSqlUpdateValues":
                        return Properties.Settings.Default.Visible_mnuScriptType_TSQL;
                    case "btnScriptTypePlSqlCreateTable":
                    case "btnScriptTypePlSqlInsertValues":
                    case "btnScriptTypePlSqlMergeValues":
                    case "btnScriptTypePlSqlSelectValues":
                    case "btnScriptTypePlSqlSelectUnion":
                    case "btnScriptTypePlSqlUpdateValues":
                    case "btn1ScriptTypePlSqlCreateTable":
                    case "btn1ScriptTypePlSqlInsertValues":
                    case "btn1ScriptTypePlSqlMergeValues":
                    case "btn1ScriptTypePlSqlSelectValues":
                    case "btn1ScriptTypePlSqlSelectUnion":
                    case "btn1ScriptTypePlSqlUpdateValues":
                        return Properties.Settings.Default.Visible_mnuScriptType_PLSQL;
                    case "btnScriptTypeDqlAppend":
                    case "btnScriptTypeDqlAppendLocked":
                    case "btnScriptTypeDqlCreate":
                    case "btnScriptTypeDqlTruncateAppend":
                    case "btnScriptTypeDqlUpdate":
                    case "btnScriptTypeDqlUpdateLocked":
                    case "btn1ScriptTypeDqlAppend":
                    case "btn1ScriptTypeDqlAppendLocked":
                    case "btn1ScriptTypeDqlCreate":
                    case "btn1ScriptTypeDqlTruncateAppend":
                    case "btn1ScriptTypeDqlUpdate":
                    case "btn1ScriptTypeDqlUpdateLocked":
                        return Properties.Settings.Default.Visible_mnuScriptType_DQL;
                    case "btnScriptTypeMarkdownTable":
                    case "btn1ScriptTypeMarkdownTable":
                        return Properties.Settings.Default.Visible_mnuScriptType_Code;
                    case "btnScriptDaxDataTable":
                    case "btn1ScriptDaxDataTable":
                    case "btnScriptTypeHtmlTable":
                    case "btnScriptTypeXmlValues":
                    case "btn1ScriptTypeHtmlTable":
                    case "btn1ScriptTypeXmlValues":
                        return Properties.Settings.Default.Visible_mnuScriptType_Code;
                    default:
                        return false;
                }
            }
            catch (Exception ex)
            {
                ErrorHandler.DisplayMessage(ex);
                return false;
            }
        }

        public void OnAction(Office.IRibbonControl control)
        {
            try
            {
                Ribbon.AppVariables.ControlLabel = GetLabelText(control);
                switch (control.Id)
                {
                    case "btnStart":
                    case "btn1Start":
                        OpenGraphData();
                        break;
                    case "btnCopyVisibleCells":
                        CopyVisibleCells();
                        break;
                    case "btnCleanData":
                    case "btn1CleanData":
                        CleanData();
                        break;
                    case "btnZeroToNull":
                        ZeroStringToNull();
                        break;
                    case "btnFormatDateColumns":
                    case "btn1FormatDateColumns":
                        FormatDateColumns();
                        break;
                    case "btnFormatDateColumnsAll":
                        FormatDateColumnsAll();
                        break;
                    case "btnFormatTimeColumns":
                    case "btn1FormatTimeColumns":
                        FormatTimeColumns();
                        break;
                    case "btnClearInteriorColor":
                        ClearInteriorColor();
                        break;
                    case "btnSeparateValues":
                    case "btn1SeparateValues":
                        SeparateValues();
                        break;
                    case "btnSettings":
                        OpenSettings();
                        break;
                    case "btnOpenReadMe":
                        OpenReadMe();
                        break;
                    case "btnOpenNewIssue":
                        OpenNewIssue();
                        break;
                    case "btnScriptTypeDqlAppend":
                    case "btn1ScriptTypeDqlAppend":
                        DqlScriptGenerator.Append();
                        break;
                    case "btnScriptTypeDqlAppendLocked":
                    case "btn1ScriptTypeDqlAppendLocked":
                        DqlScriptGenerator.AppendLocked();
                        break;
                    case "btnScriptTypeDqlCreate":
                    case "btn1ScriptTypeDqlCreate":
                        DqlScriptGenerator.Create();
                        break;
                    case "btnScriptTypeDqlTruncateAppend":
                    case "btn1ScriptTypeDqlTruncateAppend":
                        DqlScriptGenerator.TruncateAppend();
                        break;
                    case "btnScriptTypeDqlUpdate":
                    case "btn1ScriptTypeDqlUpdate":
                        DqlScriptGenerator.Update();
                        break;
                    case "btnScriptTypeDqlUpdateLocked":
                    case "btn1ScriptTypeDqlUpdateLocked":
                        DqlScriptGenerator.UpdateLocked();
                        break;
                    case "btnScriptTypeMarkdownTable":
                    case "btn1ScriptTypeMarkdownTable":
                        MarkupScriptGenerator.MarkdownTable();
                        break;
                    case "btnScriptTypeHtmlTable":
                    case "btn1ScriptTypeHtmlTable":
                        MarkupScriptGenerator.HtmlTable();
                        break;
                    case "btnScriptTypePlSqlCreateTable":
                    case "btn1ScriptTypePlSqlCreateTable":
                        PlSqlScriptGenerator.CreateTable();
                        break;
                    case "btnScriptTypePlSqlInsertValues":
                    case "btn1ScriptTypePlSqlInsertValues":
                        PlSqlScriptGenerator.InsertValues();
                        break;
                    case "btnScriptTypePlSqlMergeValues":
                    case "btn1ScriptTypePlSqlMergeValues":
                        PlSqlScriptGenerator.MergeValues();
                        break;
                    case "btnScriptTypePlSqlSelectValues":
                    case "btn1ScriptTypePlSqlSelectValues":
                        PlSqlScriptGenerator.SelectValues();
                        break;
                    case "btnScriptTypePlSqlSelectUnion":
                    case "btn1ScriptTypePlSqlSelectUnion":
                        PlSqlScriptGenerator.SelectUnion();
                        break;
                    case "btnScriptTypePlSqlUpdateValues":
                    case "btn1ScriptTypePlSqlUpdateValues":
                        PlSqlScriptGenerator.UpdateValues();
                        break;
                    case "btnScriptTypeTSqlCreateTable":
                    case "btn1ScriptTypeTSqlCreateTable":
                        TSqlScriptGenerator.CreateTable();
                        break;
                    case "btnScriptTypeTSqlInsertValues":
                    case "btn1ScriptTypeTSqlInsertValues":
                        TSqlScriptGenerator.InsertValues();
                        break;
                    case "btnScriptTypeTSqlMergeValues":
                    case "btn1ScriptTypeTSqlMergeValues":
                        TSqlScriptGenerator.MergeValues();
                        break;
                    case "btnScriptTypeTSqlSelectValues":
                    case "btn1ScriptTypeTSqlSelectValues":
                        TSqlScriptGenerator.SelectValues();
                        break;
                    case "btnScriptTypeTSqlSelectUnion":
                    case "btn1ScriptTypeTSqlSelectUnion":
                        TSqlScriptGenerator.SelectUnion();
                        break;
                    case "btnScriptTypeTSqlUpdateValues":
                    case "btn1ScriptTypeTSqlUpdateValues":
                        TSqlScriptGenerator.UpdateValues();
                        break;
                    case "btnScriptTypeXmlValues":
                    case "btn1ScriptTypeXmlValues":
                        MarkupScriptGenerator.XmlValues();
                        break;
                    case "btnFormatDate":
                    case "btnFormatTime":
                    case "btnTableAlias":
                        AppVariables.TableName = control.Tag;
                        OpenTableDataPane();
                        break;
                    case "btnSnippingTool":
                    case "btnSnippingTool1":
                        OpenSnippingTool();
                        break;
                    case "btnSheetVisibility":
                        OpenSheetVisibility();
                        break;
                    case "btnScriptDaxDataTable":
                    case "btn1ScriptDaxDataTable":
                        DaxScriptGenerator.DataTable();
                        break;
                }
            }
            catch (Exception ex)
            {
                ErrorHandler.DisplayMessage(ex);
            }

        }

        public void OnAction_Checkbox(Office.IRibbonControl control, bool pressed)
        {
            try
            {
                switch (control.Id)
                {

                    case "chkBackstageTsql":
                        Properties.Settings.Default.Visible_mnuScriptType_TSQL = pressed;
                        break;
                    case "chkBackstagePlsql":
                        Properties.Settings.Default.Visible_mnuScriptType_PLSQL = pressed;
                        break;
                    case "chkBackstageDql":
                        Properties.Settings.Default.Visible_mnuScriptType_DQL = pressed;
                        break;
                    case "chkBackstageCode":
                        Properties.Settings.Default.Visible_mnuScriptType_Code = pressed;
                        break;
                }

                ribbon.Invalidate();

            }
            catch (Exception)
            {
                //ErrorHandler.DisplayMessage(ex);
            }

        }

        public void OnChange(Office.IRibbonControl control, string text)
        {
            try
            {
                switch (control.Id)
                {
                    case "cboFormatDate":
                        Properties.Settings.Default.Table_ColumnFormatDate = text;
                        Data.InsertRecord(Data.GetTable("DateFormat"), text);
                        break;
                    case "cboFormatTime":
                        Properties.Settings.Default.Table_ColumnFormatTime = text;
                        Data.InsertRecord(Data.GetTable("TimeFormat"), text);
                        break;
                    case "cboTableAlias":
                        Properties.Settings.Default.Table_ColumnTableAlias = text;
                        Data.InsertRecord(Data.GetTable("TableAlias"), text);
                        break;
                    case "txtColumnSeparateValuesDelimiter":
                        Properties.Settings.Default.Table_ColumnSeparateValuesDelimiter = Convert.ToChar(text);
                        break;
                    case "txtBlankValuesReplacement":
                        Properties.Settings.Default.Table_ColumnScriptNull = text;
                        break;
                }
            }
            catch (Exception ex)
            {
                ErrorHandler.DisplayMessage(ex);
            }
            finally
            {
                Properties.Settings.Default.Save();
                ribbon.InvalidateControl(control.Id);
            }
        }

        #endregion

        #region | Ribbon Buttons |

        public void CopyVisibleCells()
        {
            Excel.Range visibleRange = null;
            try
            {
                if (ErrorHandler.IsEnabled(true) == false)
                {
                    return;
                }
                ErrorHandler.CreateLogRecord();
                visibleRange = Globals.ThisAddIn.Application.Selection.SpecialCells(Excel.XlCellType.xlCellTypeVisible);
                visibleRange.Copy();
            }
            catch (Exception ex)
            {
                ErrorHandler.DisplayMessage(ex);
            }
            finally
            {
                if (visibleRange != null)
                    Marshal.ReleaseComObject(visibleRange);
            }
        }

        public void CleanData()
        {
            Excel.ListObject tbl = null;
            Excel.Range activeCell = null;
            Excel.Range usedRange = null;
            Excel.Range cells = null;
            Excel.WorksheetFunction worksheetFunction = null;
            try
            {
                if (ErrorHandler.IsAvailable(true) == false)
                {
                    return;
                }
                ErrorHandler.CreateLogRecord();
                activeCell = Globals.ThisAddIn.Application.ActiveCell;
                tbl = activeCell.ListObject;
                string c = string.Empty;
                string cc = string.Empty;
                int cnt = 0;
                Cursor.Current = System.Windows.Forms.Cursors.WaitCursor;
                usedRange = tbl.Range;
                worksheetFunction = Globals.ThisAddIn.Application.WorksheetFunction;
                cells = usedRange.Cells;
                Excel.ListColumns listColumns = tbl.ListColumns;
                int n;
                try { n = listColumns.Count; }
                finally { Marshal.ReleaseComObject(listColumns); }
                Excel.ListRows listRows = tbl.ListRows;
                int m;
                try { m = listRows.Count; }
                finally { Marshal.ReleaseComObject(listRows); }
                for (int i = 0; i <= m; i++) // by row
                {
                    for (int j = 1; j <= n; j++) // by column
                    {
                        Excel.Range cell = null;
                        Excel.Interior cellInterior = null;
                        try
                        {
                            cell = cells[i + 1, j];
                            object value = cell.Value2;
                            if (value != null)
                            {
                                c = value.ToString();  // can't convert null to string
                                if (worksheetFunction.IsText(c))
                                {
                                    cc = worksheetFunction.Clean(c.Trim());
                                    if ((cc != c))
                                    {
                                        if (Convert.ToBoolean(cell.HasFormula) == false)
                                        {
                                            cell.Value = cc;
                                            cellInterior = cell.Interior;
                                            cellInterior.Color = Properties.Settings.Default.Table_ColumnCleanedColour;
                                            cnt = cnt + 1;
                                        }
                                    }
                                    string qt = Properties.Settings.Default.Table_ColumnScriptQuote;
                                    if (cell.PrefixCharacter == qt)  // show the leading apostrophe in the cell by doubling the value.
                                    {
                                        cell.Value = qt + qt + cell.Value;
                                        if (cellInterior == null) { cellInterior = cell.Interior; }
                                        cellInterior.Color = Properties.Settings.Default.Table_ColumnCleanedColour;
                                    }
                                }
                            }
                        }
                        finally
                        {
                            if (cellInterior != null) { Marshal.ReleaseComObject(cellInterior); }
                            if (cell != null) { Marshal.ReleaseComObject(cell); }
                        }
                    }
                }
                MessageBox.Show("The number of cells cleaned: " + cnt.ToString(), "Cleaning has finished", MessageBoxButtons.OK, MessageBoxIcon.Information);
            }
            catch (Exception ex)
            {
                ErrorHandler.DisplayMessage(ex);
            }
            finally
            {
                Cursor.Current = System.Windows.Forms.Cursors.Arrow;
                if (worksheetFunction != null) { Marshal.ReleaseComObject(worksheetFunction); }
                if (cells != null) { Marshal.ReleaseComObject(cells); }
                if (usedRange != null) { Marshal.ReleaseComObject(usedRange); }
                if (tbl != null) { Marshal.ReleaseComObject(tbl); }
                if (activeCell != null) { Marshal.ReleaseComObject(activeCell); }
            }
        }

        public void ZeroStringToNull()
        {
            Excel.ListObject tbl = null;
            Excel.Range activeCell = null;
            Excel.Range usedRange = null;
            Excel.Range cells = null;
            try
            {
                if (ErrorHandler.IsAvailable(true) == false)
                {
                    return;
                }
                ErrorHandler.CreateLogRecord();
                activeCell = Globals.ThisAddIn.Application.ActiveCell;
                tbl = activeCell.ListObject;
                int cnt = 0;
                Cursor.Current = System.Windows.Forms.Cursors.WaitCursor;
                usedRange = tbl.Range;
                cells = usedRange.Cells;
                Excel.ListColumns listColumns = tbl.ListColumns;
                int n;
                try { n = listColumns.Count; }
                finally { Marshal.ReleaseComObject(listColumns); }
                Excel.ListRows listRows = tbl.ListRows;
                int m;
                try { m = listRows.Count; }
                finally { Marshal.ReleaseComObject(listRows); }
                for (int i = 0; i <= m; i++) // by row
                {
                    for (int j = 1; j <= n; j++) // by column
                    {
                        Excel.Range cell = null;
                        Excel.Interior cellInterior = null;
                        try
                        {
                            cell = cells[i + 1, j];
                            if (cell.Value2 == null)
                            {
                                cell.Value = Properties.Settings.Default.Table_ColumnScriptNull;
                                cellInterior = cell.Interior;
                                cellInterior.Color = Properties.Settings.Default.Table_ColumnCleanedColour;
                                cnt = cnt + 1;
                            }
                        }
                        finally
                        {
                            if (cellInterior != null) { Marshal.ReleaseComObject(cellInterior); }
                            if (cell != null) { Marshal.ReleaseComObject(cell); }
                        }
                    }
                }
                MessageBox.Show("The number of cells converted to " + Properties.Settings.Default.Table_ColumnScriptNull + ": " + cnt.ToString(), "Converting has finished", MessageBoxButtons.OK, MessageBoxIcon.Information);
            }
            catch (Exception ex)
            {
                ErrorHandler.DisplayMessage(ex);
            }
            finally
            {
                Cursor.Current = System.Windows.Forms.Cursors.Arrow;
                if (cells != null) { Marshal.ReleaseComObject(cells); }
                if (usedRange != null) { Marshal.ReleaseComObject(usedRange); }
                if (tbl != null) { Marshal.ReleaseComObject(tbl); }
                if (activeCell != null) { Marshal.ReleaseComObject(activeCell); }
            }
        }

        public void FormatDateColumns()
        {
            Excel.ListObject tbl = null;
            Excel.ListColumns columns = null;
            Excel.Range cellCurrent = null;
            try
            {
                if (ErrorHandler.IsAvailable(true) == false)
                {
                    return;
                }
                ErrorHandler.CreateLogRecord();
                tbl = Globals.ThisAddIn.Application.ActiveCell.ListObject;
                cellCurrent = Globals.ThisAddIn.Application.ActiveCell;
                int columnIndex = cellCurrent.Column;
                Cursor.Current = System.Windows.Forms.Cursors.WaitCursor;
                columns = tbl.ListColumns;
                for (int index = 1; index <= columns.Count; index++)
                {
                    Excel.ListColumn column = null;
                    Excel.Range dataBodyRange = null;
                    try
                    {
                        column = columns[index];
                        if (column.Index == columnIndex)
                        {
                            dataBodyRange = column.DataBodyRange;
                            dataBodyRange.NumberFormat = Properties.Settings.Default.Table_ColumnFormatDate;
                            dataBodyRange.HorizontalAlignment = Excel.Constants.xlCenter;
                        }
                    }
                    finally
                    {
                        if (dataBodyRange != null) { Marshal.ReleaseComObject(dataBodyRange); }
                        if (column != null) { Marshal.ReleaseComObject(column); }
                    }
                }
            }
            catch (System.Runtime.InteropServices.COMException ex)
            {
                ErrorHandler.DisplayMessage(ex);
            }
            catch (Exception ex)
            {
                ErrorHandler.DisplayMessage(ex);
            }
            finally
            {
                Cursor.Current = System.Windows.Forms.Cursors.Arrow;
                if (cellCurrent != null) { Marshal.ReleaseComObject(cellCurrent); }
                if (columns != null) { Marshal.ReleaseComObject(columns); }
                if (tbl != null) { Marshal.ReleaseComObject(tbl); }
            }
        }

        public void FormatDateColumnsAll()
        {
            Excel.ListObject tbl = null;
            Excel.ListColumns columns = null;

            try
            {
                if (ErrorHandler.IsAvailable(true) == false)
                {
                    return;
                }
                ErrorHandler.CreateLogRecord();
                tbl = Globals.ThisAddIn.Application.ActiveCell.ListObject;
                Cursor.Current = System.Windows.Forms.Cursors.WaitCursor;
                columns = tbl.ListColumns;
                for (int index = 1; index <= columns.Count; index++)
                {
                    Excel.ListColumn column = null;
                    Excel.Range cell = null;
                    Excel.Range dataBodyRange = null;
                    try
                    {
                        column = columns[index];
                        dataBodyRange = column.DataBodyRange;
                        cell = FirstNotNullCellInColumn(dataBodyRange);
                        if (cell != null &&
                            (cell.NumberFormat.ToString() == Properties.Settings.Default.Table_ColumnFormatDatePaste | ErrorHandler.IsDate(cell.Value)))
                        {
                            dataBodyRange.NumberFormat = Properties.Settings.Default.Table_ColumnFormatDate;
                            dataBodyRange.HorizontalAlignment = Excel.Constants.xlCenter;
                        }
                    }
                    finally
                    {
                        if (cell != null) { Marshal.ReleaseComObject(cell); }
                        if (dataBodyRange != null) { Marshal.ReleaseComObject(dataBodyRange); }
                        if (column != null) { Marshal.ReleaseComObject(column); }
                    }
                }
            }
            catch (System.Runtime.InteropServices.COMException ex)
            {
                ErrorHandler.DisplayMessage(ex);
            }
            catch (Exception ex)
            {
                ErrorHandler.DisplayMessage(ex);
            }
            finally
            {
                Cursor.Current = System.Windows.Forms.Cursors.Arrow;
                if (columns != null) { Marshal.ReleaseComObject(columns); }
                if (tbl != null) { Marshal.ReleaseComObject(tbl); }
            }
        }

        public void FormatTimeColumns()
        {
            Excel.ListObject tbl = null;
            Excel.ListColumns columns = null;
            Excel.Range cellCurrent = null;
            try
            {
                if (ErrorHandler.IsAvailable(true) == false)
                {
                    return;
                }
                ErrorHandler.CreateLogRecord();
                tbl = Globals.ThisAddIn.Application.ActiveCell.ListObject;
                cellCurrent = Globals.ThisAddIn.Application.ActiveCell;
                int columnIndex = cellCurrent.Column;
                Cursor.Current = System.Windows.Forms.Cursors.WaitCursor;
                columns = tbl.ListColumns;
                for (int index = 1; index <= columns.Count; index++)
                {
                    Excel.ListColumn column = null;
                    Excel.Range dataBodyRange = null;
                    try
                    {
                        column = columns[index];
                        if (column.Index == columnIndex)
                        {
                            dataBodyRange = column.DataBodyRange;
                            dataBodyRange.NumberFormat = Properties.Settings.Default.Table_ColumnFormatTime;
                            dataBodyRange.HorizontalAlignment = Excel.Constants.xlCenter;
                        }
                    }
                    finally
                    {
                        if (dataBodyRange != null) { Marshal.ReleaseComObject(dataBodyRange); }
                        if (column != null) { Marshal.ReleaseComObject(column); }
                    }
                }
            }
            catch (System.Runtime.InteropServices.COMException ex)
            {
                ErrorHandler.DisplayMessage(ex);
            }
            catch (Exception ex)
            {
                ErrorHandler.DisplayMessage(ex);
            }
            finally
            {
                Cursor.Current = System.Windows.Forms.Cursors.Arrow;
                if (cellCurrent != null) { Marshal.ReleaseComObject(cellCurrent); }
                if (columns != null) { Marshal.ReleaseComObject(columns); }
                if (tbl != null) { Marshal.ReleaseComObject(tbl); }
            }
        }

        public void FormatAsTable()
        {
            Excel.Range range = null;
            string tableName = AssemblyInfo.Title + " " + DateTime.Now.ToString("yyyy-MM-ddThh:mm:ss:fffzzz");
            string tableStyle = Properties.Settings.Default.Table_StyleName;
            try
            {
                if (ErrorHandler.IsValidListObject(false) == true)
                {
                    return;
                }
                ErrorHandler.CreateLogRecord();
                range = Globals.ThisAddIn.Application.Selection;
                Cursor.Current = System.Windows.Forms.Cursors.WaitCursor;

                range.Worksheet.ListObjects.Add(Excel.XlListObjectSourceType.xlSrcRange, range, System.Type.Missing, Excel.XlYesNoGuess.xlYes, System.Type.Missing).Name = tableName;
                range.Select();
                range.Worksheet.ListObjects[tableName].TableStyle = tableStyle;
                ribbon.ActivateTab("tabScriptHelp");

            }
            catch (System.Runtime.InteropServices.COMException ex)
            {
                ErrorHandler.DisplayMessage(ex);
            }
            catch (Exception ex)
            {
                ErrorHandler.DisplayMessage(ex);
            }
            finally
            {
                Cursor.Current = System.Windows.Forms.Cursors.Arrow;
                if (range != null)
                    Marshal.ReleaseComObject(range);
            }
        }

        public void ClearInteriorColor()
        {
            Excel.ListObject tbl = null;
            Excel.Range activeCell = null;
            Excel.Range rng = null;
            Excel.Range dataBodyRange = null;
            Excel.Interior dataBodyInterior = null;
            Excel.Font dataBodyFont = null;
            Excel.Range columns = null;
            Excel.Range entireColumns = null;
            Excel.Range cells = null;
            try
            {
                if (ErrorHandler.IsAvailable(true) == false)
                {
                    return;
                }
                ErrorHandler.CreateLogRecord();
                activeCell = Globals.ThisAddIn.Application.ActiveCell;
                tbl = activeCell.ListObject;
                Cursor.Current = System.Windows.Forms.Cursors.WaitCursor;
                dataBodyRange = tbl.DataBodyRange;
                dataBodyInterior = dataBodyRange.Interior;
                dataBodyInterior.ColorIndex = Excel.Constants.xlNone;
                dataBodyFont = dataBodyRange.Font;
                dataBodyFont.ColorIndex = Excel.Constants.xlAutomatic;
                rng = tbl.Range;
                columns = rng.Columns;
                entireColumns = columns.EntireColumn;
                cells = rng.Cells;
                int columnCount = columns.Count;
                for (int i = 1; i <= columnCount; i++)
                {
                    Excel.Range entireColumn = null;
                    Excel.Range header = null;
                    Excel.Interior headerInterior = null;
                    try
                    {
                        entireColumn = entireColumns[i];
                        if (entireColumn.Hidden == false)
                        {
                            header = cells[1, i];
                            headerInterior = header.Interior;
                            headerInterior.ColorIndex = Excel.Constants.xlNone;
                            header.HorizontalAlignment = Excel.Constants.xlCenter;
                            header.VerticalAlignment = Excel.Constants.xlCenter;
                        }
                    }
                    finally
                    {
                        if (headerInterior != null) { Marshal.ReleaseComObject(headerInterior); }
                        if (header != null) { Marshal.ReleaseComObject(header); }
                        if (entireColumn != null) { Marshal.ReleaseComObject(entireColumn); }
                    }
                }
            }
            catch (System.Runtime.InteropServices.COMException ex)
            {
                ErrorHandler.DisplayMessage(ex);
            }
            catch (Exception ex)
            {
                ErrorHandler.DisplayMessage(ex);
            }
            finally
            {
                Cursor.Current = System.Windows.Forms.Cursors.Arrow;
                if (cells != null) { Marshal.ReleaseComObject(cells); }
                if (entireColumns != null) { Marshal.ReleaseComObject(entireColumns); }
                if (columns != null) { Marshal.ReleaseComObject(columns); }
                if (dataBodyFont != null) { Marshal.ReleaseComObject(dataBodyFont); }
                if (dataBodyInterior != null) { Marshal.ReleaseComObject(dataBodyInterior); }
                if (dataBodyRange != null) { Marshal.ReleaseComObject(dataBodyRange); }
                if (rng != null) { Marshal.ReleaseComObject(rng); }
                if (tbl != null) { Marshal.ReleaseComObject(tbl); }
                if (activeCell != null) { Marshal.ReleaseComObject(activeCell); }
            }
        }

        public void SeparateValues()
        {
            Excel.ListObject tbl = null;
            Excel.ListRows listRows = null;
            Excel.Range activeCell = null;
            Excel.Range tableRange = null;
            Excel.Range tableRows = null;
            Excel.Range tableCells = null;
            try
            {
                if (ErrorHandler.IsAvailable(true) == false)
                {
                    return;
                }
                ErrorHandler.CreateLogRecord();
                activeCell = Globals.ThisAddIn.Application.ActiveCell;
                tbl = activeCell.ListObject;
                Cursor.Current = System.Windows.Forms.Cursors.WaitCursor;
                listRows = tbl.ListRows;
                int m = listRows.Count;
                int a = m;
                int columnIndex = activeCell.Column;
                tableRange = tbl.Range;
                tableRows = tableRange.Rows;
                tableCells = tableRange.Cells;

                for (int i = 1; i <= m + 1; i++) // by row
                {
                    Excel.Range currentCell = null;
                    try
                    {
                        currentCell = tableCells[i, columnIndex];
                        object value = currentCell.Value2;
                        Marshal.ReleaseComObject(currentCell);
                        currentCell = null;
                        if (value != null)
                        {
                            string cellValue = value.ToString();
                            string[] metadata = cellValue.Split(Properties.Settings.Default.Table_ColumnSeparateValuesDelimiter);
                            int countValues = metadata.Length - 1;
                            if (countValues > 0)
                            {
                                //if the column value has multiple values then create a new row per value
                                for (int j = 1; j <= countValues; j++) // by value
                                {
                                    Excel.ListRow insertedRow = null;
                                    try
                                    {
                                        insertedRow = listRows.Add(i);
                                    }
                                    finally
                                    {
                                        if (insertedRow != null) { Marshal.ReleaseComObject(insertedRow); }
                                    }

                                    Marshal.ReleaseComObject(tableCells);
                                    tableCells = null;
                                    Marshal.ReleaseComObject(tableRows);
                                    tableRows = null;
                                    Marshal.ReleaseComObject(tableRange);
                                    tableRange = tbl.Range;
                                    tableRows = tableRange.Rows;
                                    tableCells = tableRange.Cells;
                                    Excel.Range sourceRow = null;
                                    Excel.Range destinationRow = null;
                                    Excel.Range destinationCell = null;
                                    try
                                    {
                                        sourceRow = tableRows[i];
                                        destinationRow = tableRows[i + 1];
                                        destinationRow.Value = sourceRow.Value;
                                        destinationCell = tableCells[i + 1, columnIndex];
                                        destinationCell.Value2 = metadata[j - 1].Trim();  // get the next value in the string
                                    }
                                    finally
                                    {
                                        if (destinationCell != null) { Marshal.ReleaseComObject(destinationCell); }
                                        if (destinationRow != null) { Marshal.ReleaseComObject(destinationRow); }
                                        if (sourceRow != null) { Marshal.ReleaseComObject(sourceRow); }
                                    }
                                }
                                Excel.Range firstCell = null;
                                try
                                {
                                    firstCell = tableCells[i, columnIndex];
                                    firstCell.Value2 = metadata[countValues].Trim(); // reset the first row value
                                }
                                finally
                                {
                                    if (firstCell != null) { Marshal.ReleaseComObject(firstCell); }
                                }
                                m += countValues; //reset the total rows
                                i += countValues; //reset the current row
                            }
                        }
                    }
                    finally
                    {
                        if (currentCell != null) { Marshal.ReleaseComObject(currentCell); }
                    }
                }
                MessageBox.Show("The number of row(s) added is " + (m - a).ToString(), "Finished Separating Values", MessageBoxButtons.OK, MessageBoxIcon.Information);
            }
            catch (Exception ex)
            {
                ErrorHandler.DisplayMessage(ex);
            }
            finally
            {
                Cursor.Current = System.Windows.Forms.Cursors.Arrow;
                if (tableCells != null) { Marshal.ReleaseComObject(tableCells); }
                if (tableRows != null) { Marshal.ReleaseComObject(tableRows); }
                if (tableRange != null) { Marshal.ReleaseComObject(tableRange); }
                if (listRows != null) { Marshal.ReleaseComObject(listRows); }
                if (tbl != null) { Marshal.ReleaseComObject(tbl); }
                if (activeCell != null) { Marshal.ReleaseComObject(activeCell); }
            }
        }

        public void OpenSettings()
        {
            try
            {
                if (myTaskPaneSettings != null)
                {
                    if (myTaskPaneSettings.Visible == true)
                    {
                        myTaskPaneSettings.Visible = false;
                    }
                    else
                    {
                        myTaskPaneSettings.Visible = true;
                    }
                }
                else
                {
                    mySettings = new TaskPane.Settings();
                    myTaskPaneSettings = Globals.ThisAddIn.CustomTaskPanes.Add(mySettings, "Settings for " + Scripts.AssemblyInfo.Title);
                    myTaskPaneSettings.DockPosition = Office.MsoCTPDockPosition.msoCTPDockPositionRight;
                    myTaskPaneSettings.DockPositionRestrict = Office.MsoCTPDockPositionRestrict.msoCTPDockPositionRestrictNoChange;
                    myTaskPaneSettings.Width = 675;
                    myTaskPaneSettings.Visible = true;
                }

            }
            catch (Exception ex)
            {
                ErrorHandler.DisplayMessage(ex);
            }
        }

        public void OpenReadMe()
        {
            ErrorHandler.CreateLogRecord();
            System.Diagnostics.Process.Start(Properties.Settings.Default.App_PathReadMe);

        }

        public void OpenNewIssue()
        {
            ErrorHandler.CreateLogRecord();
            System.Diagnostics.Process.Start(Properties.Settings.Default.App_PathNewIssue);

        }

        public void OpenGraphData()
        {
            try
            {
                if (myTaskPaneGraphData != null)
                {
                    if (myTaskPaneGraphData.Visible == true)
                    {
                        myTaskPaneGraphData.Visible = false;
                    }
                    else
                    {
                        myTaskPaneGraphData.Visible = true;
                    }
                }
                else
                {
                    myGraphData = new TaskPane.GraphData();
                    myTaskPaneGraphData = Globals.ThisAddIn.CustomTaskPanes.Add(myGraphData, "Graph Data for " + Scripts.AssemblyInfo.Title);
                    myTaskPaneGraphData.DockPosition = Office.MsoCTPDockPosition.msoCTPDockPositionRight;
                    myTaskPaneGraphData.DockPositionRestrict = Office.MsoCTPDockPositionRestrict.msoCTPDockPositionRestrictNoChange;
                    myTaskPaneGraphData.Width = 300;
                    myTaskPaneGraphData.Visible = true;
                }

            }
            catch (Exception ex)
            {
                ErrorHandler.DisplayMessage(ex);
            }

        }

        public void OpenSheetVisibility()
        {
            try
            {
                if (myTaskPaneWorksheetList != null)
                {
                    if (myTaskPaneWorksheetList.Visible == true)
                    {
                        myTaskPaneWorksheetList.Visible = false;
                    }
                    else
                    {
                        myTaskPaneWorksheetList.Visible = true;
                    }
                }
                else
                {
                    myWorksheetList = new TaskPane.WorksheetList();
                    myTaskPaneWorksheetList = Globals.ThisAddIn.CustomTaskPanes.Add(myWorksheetList, "Worksheet List");
                    myTaskPaneWorksheetList.DockPosition = Office.MsoCTPDockPosition.msoCTPDockPositionRight;
                    myTaskPaneWorksheetList.DockPositionRestrict = Office.MsoCTPDockPositionRestrict.msoCTPDockPositionRestrictNoChange;
                    myTaskPaneWorksheetList.Width = 300;
                    myTaskPaneWorksheetList.Visible = true;
                }

            }
            catch (Exception ex)
            {
                ErrorHandler.DisplayMessage(ex);
            }
        }

        public void OpenSnippingTool()
        {
            string filePath;
            try
            {
                if (System.Environment.Is64BitOperatingSystem)
                {
                    filePath = "SnippingTool.exe";
                }
                else
                {
                    filePath = "C:\\Windows\\system32\\SnippingTool.exe";
                }
                System.Diagnostics.Process.Start(filePath);

            }
            catch (Exception ex)
            {
                ErrorHandler.DisplayMessage(ex);
            }
        }

        #endregion

        #region | Subroutines |

        public static string ApplyTextQuotes(Excel.ListColumn col)
        {
            return ExcelColumnFormatter.ApplyTextQuotes(col);
        }

        public static string ConcatenateColumnNames(Excel.Range rng, string tableAliasName = "", string prefixChar = "", string suffixChar = "", string selectionChar = ", ")
        {
            return ExcelRangeParser.ConcatenateColumnNames(rng, tableAliasName, prefixChar, suffixChar, selectionChar);
        }

        public static string ConcatenateColumnNamesJoin(Excel.Range rng, string tableAliasNameTarget, string tableAliasNameSource, string joinPrefix)
        {
            return ExcelRangeParser.ConcatenateColumnNamesJoin(rng, tableAliasNameTarget, tableAliasNameSource, joinPrefix);
        }

        public static Excel.Range FirstNotNullCellInColumn(Excel.Range rng)
        {
            return ExcelRangeParser.FirstNotNullCellInColumn(rng);
        }

        public static string FormatCellText(Excel.ListColumn col, string fmt)
        {
            try
            {
                return ExcelColumnFormatter.FormatCellText(col.Name, fmt);
            }
            catch (Exception ex)
            {
                ErrorHandler.DisplayMessage(ex);
                return string.Empty;
            }
        }

        public static string GetColumnFormat(Excel.ListColumn col)
        {
            return ExcelColumnFormatter.GetColumnFormat(col);
        }

        public static int GetSqlDataType(Excel.ListColumn col)
        {
            return ExcelColumnFormatter.GetSqlDataType(col);
        }

        public int GetListItemCount(string valueList, string delimiter)
        {
            try
            {
                string[] comboList = valueList.Split(delimiter.ToCharArray());
                return comboList.Length;

            }
            catch (Exception ex)
            {
                ErrorHandler.DisplayMessage(ex);
                return 0;
            }
        }

        public void InvalidateRibbon()
        {
            ribbon.Invalidate();
        }

        public static void OpenScriptPane()
        {
            try
            {
                if (myTaskPaneScript != null)
                {
                    myTaskPaneScript.Dispose();
                    myScript.Dispose();
                }
                myScript = new TaskPane.Script();
                myTaskPaneScript = Globals.ThisAddIn.CustomTaskPanes.Add(myScript, Ribbon.AppVariables.ControlLabel);
                myTaskPaneScript.DockPosition = Office.MsoCTPDockPosition.msoCTPDockPositionRight;
                myTaskPaneScript.DockPositionRestrict = Office.MsoCTPDockPositionRestrict.msoCTPDockPositionRestrictNoChange;
                myTaskPaneScript.Width = 675;
                myTaskPaneScript.Visible = true;

            }
            catch (Exception ex)
            {
                ErrorHandler.DisplayMessage(ex);
            }
        }

        public void OpenTableDataPane()
        {
            try
            {
                if (myTaskPaneTableData != null)
                {
                    myTaskPaneTableData.Dispose();
                    myTableData.Dispose();
                }
                myTableData = new TaskPane.TableData();
                myTaskPaneTableData = Globals.ThisAddIn.CustomTaskPanes.Add(myTableData, Ribbon.AppVariables.TableName);
                myTaskPaneTableData.DockPosition = Office.MsoCTPDockPosition.msoCTPDockPositionRight;
                myTaskPaneTableData.DockPositionRestrict = Office.MsoCTPDockPositionRestrict.msoCTPDockPositionRestrictNoChange;
                myTaskPaneTableData.Width = 300;
                myTaskPaneTableData.Visible = true;

            }
            catch (Exception ex)
            {
                ErrorHandler.DisplayMessage(ex);
            }
        }

        public string UpdateDateFormatComboBoxSource(int itemIndex)
        {
            try
            {
                return Data.GetTable("DateFormat").DefaultView[itemIndex]["FormatString"].ToString();
            }
            catch (Exception ex)
            {
                ErrorHandler.DisplayMessage(ex);
                return string.Empty;
            }
        }

        public string UpdateTimeFormatComboBoxSource(int itemIndex)
        {
            try
            {
                return Data.GetTable("TimeFormat").DefaultView[itemIndex]["FormatString"].ToString();
            }
            catch (Exception ex)
            {
                ErrorHandler.DisplayMessage(ex);
                return string.Empty;
            }
        }

        public string UpdateTableAliasComboBoxSource(int itemIndex)
        {
            try
            {
                return Data.GetTable("TableAlias").DefaultView[itemIndex]["TableName"].ToString();
            }
            catch (Exception ex)
            {
                ErrorHandler.DisplayMessage(ex);
                return string.Empty;
            }

        }

        public static string GetCommentHeader(string purposeLine = "", string prefix = "/*", string suffix = "*/")
        {
            return ScriptGenerationHelpers.BuildCommentHeader(purposeLine, prefix, suffix);
        }

        #endregion

    }

    internal static class ExcelRangeParser
    {
        public static string ConcatenateColumnNames(Excel.Range range, string tableAliasName = "", string prefixChar = "", string suffixChar = "", string selectionChar = ", ")
        {
            Excel.Range columns = null;
            Excel.Range entireColumns = null;
            Excel.Range cells = null;
            try
            {
                System.Text.StringBuilder columnNames = new System.Text.StringBuilder();
                if (tableAliasName != string.Empty)
                {
                    tableAliasName += ".";
                }
                columns = range.Columns;
                entireColumns = columns.EntireColumn;
                cells = range.Cells;
                int columnCount = columns.Count;
                for (int i = 1; i <= columnCount - 1; i++)
                {
                    Excel.Range entireColumn = null;
                    Excel.Range headerCell = null;
                    try
                    {
                        entireColumn = entireColumns[i];
                        if (entireColumn.Hidden == false)
                        {
                            headerCell = cells[1, i];
                            columnNames.Append(selectionChar).Append(tableAliasName).Append(prefixChar)
                                .Append(headerCell.Value2).Append(suffixChar);
                        }
                    }
                    finally
                    {
                        if (headerCell != null) { Marshal.ReleaseComObject(headerCell); }
                        if (entireColumn != null) { Marshal.ReleaseComObject(entireColumn); }
                    }
                }
                string result = columnNames.ToString();
                if (selectionChar.Length > 0 && result.StartsWith(selectionChar, StringComparison.Ordinal))
                {
                    result = result.Substring(selectionChar.Length);
                }
                return result;
            }
            catch (Exception)
            {
                return string.Empty;
            }
            finally
            {
                if (cells != null) { Marshal.ReleaseComObject(cells); }
                if (entireColumns != null) { Marshal.ReleaseComObject(entireColumns); }
                if (columns != null) { Marshal.ReleaseComObject(columns); }
            }
        }

        public static string ConcatenateColumnNamesJoin(Excel.Range range, string tableAliasNameTarget, string tableAliasNameSource, string joinPrefix)
        {
            Excel.Range columns = null;
            Excel.Range entireColumns = null;
            Excel.Range cells = null;
            try
            {
                System.Text.StringBuilder columnNames = new System.Text.StringBuilder();
                columns = range.Columns;
                entireColumns = columns.EntireColumn;
                cells = range.Cells;
                int columnCount = columns.Count;
                for (int i = 1; i <= columnCount - 1; i++)
                {
                    Excel.Range entireColumn = null;
                    Excel.Range headerCell = null;
                    try
                    {
                        entireColumn = entireColumns[i];
                        if (entireColumn.Hidden == false)
                        {
                            headerCell = cells[1, i];
                            object columnName = headerCell.Value2;
                            columnNames.Append(joinPrefix).Append(tableAliasNameTarget).Append(".[")
                                .Append(columnName).Append("] = ")
                                .Append(tableAliasNameSource).Append(".[")
                                .Append(columnName).Append("]")
                                .Append(Environment.NewLine);
                        }
                    }
                    finally
                    {
                        if (headerCell != null) { Marshal.ReleaseComObject(headerCell); }
                        if (entireColumn != null) { Marshal.ReleaseComObject(entireColumn); }
                    }
                }
                string result = columnNames.ToString();
                if (result.Length < joinPrefix.Length)
                {
                    return string.Empty;
                }
                return new string(' ', joinPrefix.Length) + result.Substring(joinPrefix.Length);
            }
            catch (Exception)
            {
                return string.Empty;
            }
            finally
            {
                if (cells != null) { Marshal.ReleaseComObject(cells); }
                if (entireColumns != null) { Marshal.ReleaseComObject(entireColumns); }
                if (columns != null) { Marshal.ReleaseComObject(columns); }
            }
        }

        public static Excel.Range FirstNotNullCellInColumn(Excel.Range range)
        {
            Excel.Range rows = null;
            try
            {
                if (range == null)
                {
                    return null;
                }

                rows = range.Rows;
                for (int index = 1; index <= rows.Count; index++)
                {
                    Excel.Range row = null;
                    Excel.Range rowCells = null;
                    Excel.Range cell = null;
                    try
                    {
                        row = rows[index];
                        rowCells = row.Cells;
                        cell = rowCells[1, 1];
                        object value = cell.Value2;
                        if (value != null && String.Compare(Convert.ToString(value), Properties.Settings.Default.Table_ColumnScriptNull, true) != 0)
                        {
                            Excel.Range result = cell;
                            cell = null;
                            return result;
                        }
                    }
                    finally
                    {
                        if (cell != null) { Marshal.ReleaseComObject(cell); }
                        if (rowCells != null) { Marshal.ReleaseComObject(rowCells); }
                        if (row != null) { Marshal.ReleaseComObject(row); }
                    }
                }
                return null;
            }
            catch (Exception ex)
            {
                ErrorHandler.DisplayMessage(ex);
                return null;
            }
            finally
            {
                if (rows != null) { Marshal.ReleaseComObject(rows); }
            }
        }
    }

    internal static class ExcelColumnFormatter
    {
        public static string ApplyTextQuotes(Excel.ListColumn column)
        {
            Excel.Range dataBodyRange = null;
            Excel.Range cell = null;
            try
            {
                dataBodyRange = column.DataBodyRange;
                cell = ExcelRangeParser.FirstNotNullCellInColumn(dataBodyRange);
                string timeFormat = Properties.Settings.Default.Table_ColumnFormatTime;
                if (GetSqlDataType(column) != Properties.Settings.Default.Column_TypeNumeric)
                {
                    return Properties.Settings.Default.Table_ColumnScriptQuote;
                }
                if (cell.NumberFormat.ToString() == timeFormat)
                {
                    return Properties.Settings.Default.Table_ColumnScriptQuote;
                }
                return string.Empty;
            }
            catch (Exception ex)
            {
                ErrorHandler.DisplayMessage(ex);
                return string.Empty;
            }
            finally
            {
                if (cell != null) { Marshal.ReleaseComObject(cell); }
                if (dataBodyRange != null) { Marshal.ReleaseComObject(dataBodyRange); }
            }
        }

        public static string FormatCellText(string columnName, string format)
        {
            string cellReference = "[" + columnName + "]";
            if (string.IsNullOrEmpty(format))
            {
                return cellReference;
            }
            return "TEXT(" + cellReference + ",\"" + format + "\")";
        }

        public static string GetColumnFormat(Excel.ListColumn column)
        {
            Excel.Range dataBodyRange = null;
            try
            {
                string format = string.Empty;
                switch (GetSqlDataType(column))
                {
                    case 2:
                        format = Properties.Settings.Default.Table_ColumnFormatDate;
                        break;
                    case 1:
                        dataBodyRange = column.DataBodyRange;
                        if (dataBodyRange.NumberFormat != null)
                        {
                            string numberFormat = dataBodyRange.NumberFormat.ToString();
                            if (numberFormat != "General")
                            {
                                format = numberFormat;
                            }
                        }
                        break;
                }
                return FormatCellText(column.Name, format);
            }
            catch (Exception ex)
            {
                ErrorHandler.DisplayMessage(ex);
                return string.Empty;
            }
            finally
            {
                if (dataBodyRange != null) { Marshal.ReleaseComObject(dataBodyRange); }
            }
        }

        public static int GetSqlDataType(Excel.ListColumn column)
        {
            Excel.Range dataBodyRange = null;
            Excel.Range cell = null;
            Excel.WorksheetFunction worksheetFunction = null;
            try
            {
                dataBodyRange = column.DataBodyRange;
                worksheetFunction = Globals.ThisAddIn.Application.WorksheetFunction;
                double notNullCount = worksheetFunction.CountIf(
                    dataBodyRange, "<>" + Properties.Settings.Default.Table_ColumnScriptNull);
                if (notNullCount == 0)
                {
                    return Properties.Settings.Default.Column_TypeText;
                }
                double numberCount = worksheetFunction.Count(dataBodyRange);
                if (numberCount == 0 || numberCount != notNullCount)
                {
                    return Properties.Settings.Default.Column_TypeText;
                }
                bool usesDateFormat = Properties.Settings.Default.Table_ColumnFormatDate.Equals(
                    dataBodyRange.NumberFormat.ToString(), StringComparison.OrdinalIgnoreCase);
                cell = ExcelRangeParser.FirstNotNullCellInColumn(dataBodyRange);
                if (ErrorHandler.IsDate(cell) || usesDateFormat)
                {
                    return Properties.Settings.Default.Column_TypeDate;
                }
                return Properties.Settings.Default.Column_TypeNumeric;
            }
            catch (Exception ex)
            {
                ErrorHandler.DisplayMessage(ex);
                return Properties.Settings.Default.Column_TypeText;
            }
            finally
            {
                if (cell != null) { Marshal.ReleaseComObject(cell); }
                if (worksheetFunction != null) { Marshal.ReleaseComObject(worksheetFunction); }
                if (dataBodyRange != null) { Marshal.ReleaseComObject(dataBodyRange); }
            }
        }
    }
}
