using System;
using System.Drawing;
using System.Linq;
using System.Windows.Forms;
using ScriptHelp.Scripts;
using ScriptHelp.Scripts.Syntax;

namespace ScriptHelp.TaskPane
{

    public partial class Script : UserControl
    {
        public Script()
        {
            InitializeComponent();
        }

        private void UpdateSqlSyntax()
        {
            try
            {
                var syntaxHighlighter = new SyntaxHighlighter(this.txtScript);
                // comment
                syntaxHighlighter.AddPattern(new PatternDefinition(@"--[^\r\n]*"), new SyntaxStyle(Color.Green));
                // comment
                syntaxHighlighter.AddPattern(new PatternDefinition(@"(/\*([^*]|[\r\n]|(\*+([^*/]|[\r\n])))*\*+/)|(//.*)"), new SyntaxStyle(Color.Green));
                // zero strings
                syntaxHighlighter.AddPattern(new PatternDefinition("''"), new SyntaxStyle(Color.Red));
                // single quote strings
                syntaxHighlighter.AddPattern(new PatternDefinition(@"\'([^']|\'\')+\'"), new SyntaxStyle(Color.Red));
                // in brackets
                //syntaxHighlighter.AddPattern(new PatternDefinition(@"\[([^']|\'\')+\]"), new SyntaxStyle(Color.Black));  //was messing up the color for CREATE table statement, not sure if I need this
                // keywords1
                syntaxHighlighter.AddPattern(new PatternDefinition("END", "XACT_ABORT", "BEGIN", "DELETE", "ROLLBACK", "COMMIT", "CREATE", "TABLE", "TRAN", "TRANSACTION", "OUTPUT", "USING", "BY", "TARGET", "WITH", "AS", "VALUES", "MERGE", "ON", "WHEN", "THEN", "UNION", "UPDATE", "SET", "WHERE", "GO", "APPEND", "INSERT", "INTO", "TRUNCATE", "REMOVE", "SELECT", "FROM", "TYPE", "FOLDER", "CABINET", "ORDER BY", "DESC", "ASC", "GROUP BY", "ALTER", "ADD", "DROP", "GROUP", "PRIMARY", "KEY", "IDENTITY", "IF"), new SyntaxStyle(Color.Blue));
                // keywords2
                syntaxHighlighter.AddPattern(new PatternDefinition("OBJECTS", "objects", "SYS", "sys"), new SyntaxStyle(Color.Green));
                // functions
                syntaxHighlighter.AddPattern(new PatternDefinition("@@SERVERNAME", "DB_NAME", "$action", "object_id", "OBJECT_ID", "UPPER", "LOWER", "SUBSTR", "COUNT", "MIN", "MAX", "AVG", "SUM", "DATEDIFF", "DATEADD", "DATEFLOOR", "DATETOSTRING", "ID", "max", "MFILE_URL"), new SyntaxStyle(Color.Fuchsia));
                // operators
                syntaxHighlighter.AddPattern(new PatternDefinition("SOURCE", "MATCHED", "+", "-", ">", "<", "&", "|", "*", "**", "!", "=", "AND", "OR", "SOME", "ALL", "ANY", "LIKE", "NOT", "NULL", "NULLDATE", "NULLSTRING", "NULLINT", "IN", "EXISTS"), new SyntaxStyle(Color.Gray));
            }
            catch (Exception ex)
            {
                ErrorHandler.DisplayMessage(ex);

            }
        }

        private void UpdateDqlSyntax()
        {
            try
            {
                var syntaxHighlighter = new SyntaxHighlighter(this.txtScript);
                // zero strings
                syntaxHighlighter.AddPattern(new PatternDefinition("''"), new SyntaxStyle(Color.Red));
                // single quote strings
                syntaxHighlighter.AddPattern(new PatternDefinition(@"\'([^']|\'\')+\'"), new SyntaxStyle(Color.Red));
                // keywords1
                syntaxHighlighter.AddPattern(new PatternDefinition("UNION", "UPDATE", "SET", "WHERE", "GO", "APPEND", "INSERT", "INTO", "TRUNCATE", "REMOVE", "SELECT", "FROM", "TYPE", "FOLDER", "CABINET", "ORDER BY", "DESC", "ASC", "GROUP BY", "ALTER", "ADD", "DROP", "GROUP"), new SyntaxStyle(Color.Blue));
                // keywords2
                syntaxHighlighter.AddPattern(new PatternDefinition("OBJECTS", "objects"), new SyntaxStyle(Color.Green));
                // functions
                syntaxHighlighter.AddPattern(new PatternDefinition("UPPER", "LOWER", "SUBSTR", "COUNT", "MIN", "MAX", "AVG", "SUM", "DATEDIFF", "DATEADD", "DATEFLOOR", "DATETOSTRING", "ID", "MFILE_URL"), new SyntaxStyle(Color.Fuchsia));
                // operators
                syntaxHighlighter.AddPattern(new PatternDefinition("+", "-", ">", "<", "&", "|", "*", "**", "!", "=", "AND", "OR", "SOME", "ALL", "ANY", "LIKE", "NOT", "NULL", "NULLDATE", "NULLSTRING", "NULLINT", "IN", "EXISTS"), new SyntaxStyle(Color.Gray));

            }
            catch (Exception ex)
            {
                ErrorHandler.DisplayMessage(ex);

            }
        }

        private void UpdateDaxSyntax()
        {
            try
            {
                var syntaxHighlighter = new SyntaxHighlighter(this.txtScript);
                syntaxHighlighter.AddPattern(new PatternDefinition(@"""([^""]|"""")*"""), new SyntaxStyle(Color.Red));
                syntaxHighlighter.AddPattern(new PatternDefinition(@"(/\*([^*]|[\r\n]|(\*+([^*/]|[\r\n])))*\*+/)|(//.*)"), new SyntaxStyle(Color.Green));
                syntaxHighlighter.AddPattern(new PatternDefinition("DEFINE", "EVALUATE", "MEASURE", "VAR", "RETURN", "ORDER BY", "START AT", "ASC", "DESC", "TABLE", "COLUMN", "MPARAMETER", "FUNCTION"), new SyntaxStyle(Color.Blue));
                syntaxHighlighter.AddPattern(new PatternDefinition("INTEGER", "DOUBLE", "CURRENCY", "DATETIME", "BOOLEAN", "STRING"), new SyntaxStyle(Color.Black));
                syntaxHighlighter.AddPattern(new PatternDefinition("DATATABLE", "ROW", "SELECTCOLUMNS", "ADDCOLUMNS", "SUMMARIZE", "SUMMARIZECOLUMNS", "CALCULATE", "CALCULATETABLE", "FILTER", "ALL", "ALLEXCEPT", "ALLSELECTED", "REMOVEFILTERS", "KEEPFILTERS", "VALUES", "DISTINCT", "RELATED", "RELATEDTABLE", "USERELATIONSHIP", "CROSSFILTER", "COUNT", "COUNTA", "COUNTAX", "COUNTBLANK", "COUNTROWS", "DISTINCTCOUNT", "SUM", "SUMX", "AVERAGE", "AVERAGEX", "MIN", "MAX", "MINX", "MAXX", "DIVIDE", "IF", "IFERROR", "SWITCH", "AND", "OR", "NOT", "COALESCE", "ISBLANK", "ISERROR", "ISNUMBER", "ISTEXT", "CONTAINS", "CONTAINSROW", "TREATAS", "LOOKUPVALUE", "PATH", "PATHITEM", "DATE", "DATEDIFF", "DATEVALUE", "YEAR", "MONTH", "DAY", "TODAY", "NOW", "FORMAT", "VALUE", "CONVERT", "BLANK"), new SyntaxStyle(Color.Fuchsia));
                syntaxHighlighter.AddPattern(new PatternDefinition("TRUE", "FALSE"), new SyntaxStyle(Color.Green));
                syntaxHighlighter.AddPattern(new PatternDefinition("&&", "||", "=", "<>", ">=", "<=", ">", "<", "+", "-", "*", "/", "^", "&", "%", "IN", "NOT"), new SyntaxStyle(Color.Gray));
            }
            catch (Exception ex)
            {
                ErrorHandler.DisplayMessage(ex);

            }
        }

        private void Script_Load(object sender, EventArgs e)
        {
            UpdateScriptText();
        }

        private void btnCopy_Click(object sender, EventArgs e)
        {
            try
            {
                this.txtScript.SelectAll();
                this.txtScript.Copy();
            }
            catch (Exception ex)
            {
                ErrorHandler.DisplayMessage(ex);

            }
        }

        private void btnSave_Click(object sender, EventArgs e)
        {
            try
            {
                ScriptFileExporter.Export(
                    Ribbon.AppVariables.FileType,
                    Properties.Settings.Default.Table_ColumnTableAlias,
                    Ribbon.AppVariables.FirstColumnName,
                    txtScript.Lines);
            }
            catch (Exception ex)
            {
                ErrorHandler.DisplayMessage(ex);

            }
        }

        public void UpdateScriptText()
        {
            try
            {
                switch (Ribbon.AppVariables.FileType)
                {
                    case "SQL":
                        UpdateSqlSyntax();
                        break;
                    case "DQL":
                        UpdateDqlSyntax();
                        break;
                    case "TXT":
                        UpdateSqlSyntax();
                        break;
                    case "XML":
                        UpdateSqlSyntax();
                        break;
                    case "DAX":
                        UpdateDaxSyntax();
                        break;
                }
                this.txtScript.Text = Ribbon.AppVariables.ScriptRange;

            }
            catch (Exception ex)
            {
                ErrorHandler.DisplayMessage(ex);

            }
        }

        private void nudFontSize_ValueChanged(object sender, EventArgs e)
        {
            try
            {
                this.txtScript.Font = new Font(this.txtScript.Font.FontFamily, Convert.ToInt32(Math.Round((this.nudFontSize.Value))));

            }
            catch (Exception ex)
            {
                ErrorHandler.DisplayMessage(ex);

            }
        }
    }

    internal static class ScriptFileExporter
    {
        public static void Export(string fileType, string tableAlias, string firstColumnName, System.Collections.Generic.IEnumerable<string> lines)
        {
            using (SaveFileDialog dialog = new SaveFileDialog())
            {
                switch (fileType)
                {
                    case "SQL":
                        dialog.FileName = "Update_" + tableAlias + ".sql";
                        dialog.Filter = "Structured Query Language | *.sql";
                        break;
                    case "DQL":
                        dialog.FileName = "Update_" + firstColumnName + ".dql";
                        dialog.Filter = "Documentum Query Language | *.dql";
                        break;
                    case "TXT":
                        dialog.FileName = tableAlias + ".txt";
                        dialog.Filter = "Text File | *.txt";
                        break;
                    case "XML":
                        dialog.FileName = tableAlias + ".xml";
                        dialog.Filter = "Extensible Markup Language | *.xml";
                        break;
                }
                if (dialog.ShowDialog() == DialogResult.OK)
                {
                    using (System.IO.StreamWriter writer = new System.IO.StreamWriter(dialog.FileName))
                    {
                        foreach (string line in lines)
                        {
                            writer.WriteLine(line);
                        }
                    }
                }
            }
        }
    }
}
