using System;
using System.Collections.Generic;
using System.Data;
using System.Linq;
using System.Text;
using Excel = Microsoft.Office.Interop.Excel;

namespace ScriptHelp.Scripts
{
    internal static class ScriptGenerationHelpers
    {
        public static string BuildCommentHeader(string purposeLine = "", string prefix = "/*", string suffix = "*/", bool singleLineComments = false)
        {
            string noteLine = string.Concat("Generated from ", AssemblyInfo.Title, " ", AssemblyInfo.FileVersion, "  ", DateTime.Now.ToString("yyyy.MM.dd HH.mm.ss"));
            string dividerLine = string.Concat(Enumerable.Repeat("-", 75));
            StringBuilder header = new StringBuilder()
                .Append(prefix).Append(dividerLine).Append(Environment.NewLine)
                .Append(singleLineComments ? prefix : string.Empty).Append(" Purpose:  ").Append(purposeLine).Append(Environment.NewLine)
                .Append(singleLineComments ? prefix : string.Empty).Append(" Note:     ").Append(noteLine).Append(Environment.NewLine)
                .Append(singleLineComments ? prefix : string.Empty).Append(" Author:   ").Append(Environment.UserName).Append(Environment.NewLine)
                .Append(singleLineComments ? prefix : string.Empty).Append(" Created:  ").Append(DateTime.Now.ToString("dd-MMM-yyyy")).Append(Environment.NewLine)
                .Append(dividerLine).Append(suffix).Append(Environment.NewLine).Append(Environment.NewLine);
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
            string headerLine = new StringBuilder(separator.Length * columnCount)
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

        public static string EscapeSqlString(string value)
        {
            return value == null ? string.Empty : value.Replace("'", "''");
        }

        public static string EscapeXmlText(string value)
        {
            if (value == null)
            {
                return string.Empty;
            }

            return value.Replace("&", "&amp;").Replace("<", "&lt;").Replace(">", "&gt;")
                .Replace("\u0022", "&quot;").Replace("'", "&apos;");
        }

        public static IReadOnlyList<int> GetVisibleRowIndexes(Excel.Range dataBodyRange)
        {
            if (dataBodyRange == null)
            {
                return Array.Empty<int>();
            }

            List<int> visibleRows = new List<int>();
            Excel.Range rows = dataBodyRange.Rows;
            int rowCount = rows.Count;
            for (int index = 1; index <= rowCount; index++)
            {
                Excel.Range row = rows[index];
                try
                {
                    if (!row.EntireRow.Hidden)
                    {
                        visibleRows.Add(index);
                    }
                }
                finally
                {
                    System.Runtime.InteropServices.Marshal.ReleaseComObject(row);
                }
            }
            return visibleRows;
        }

        public static IReadOnlyList<Excel.ListColumn> GetVisibleSourceColumns(Excel.ListObject table, Excel.ListColumn excludedColumn)
        {
            List<Excel.ListColumn> columns = new List<Excel.ListColumn>();
            if (table == null)
            {
                return columns;
            }

            for (int index = 1; index <= table.ListColumns.Count; index++)
            {
                Excel.ListColumn column = table.ListColumns[index];
                if (excludedColumn != null && column.Index == excludedColumn.Index)
                {
                    continue;
                }
                if (!column.Range.EntireColumn.Hidden)
                {
                    columns.Add(column);
                }
            }
            return columns;
        }

        public static string GetColumnNameForXml(string columnName)
        {
            return columnName.Trim().Replace(" ", "_").ToLowerInvariant();
        }

        public static bool TryGetColumnValues(DataTable table, string columnName, out string[] values)
        {
            values = null;
            if (table == null || !table.Columns.Contains(columnName))
            {
                return false;
            }

            values = table.Rows.Cast<DataRow>()
                .Select(row => Convert.ToString(row[columnName]))
                .ToArray();
            return true;
        }
    }
}
