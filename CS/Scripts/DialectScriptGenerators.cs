namespace ScriptHelp.Scripts
{
    internal static class DqlScriptGenerator
    {
        public static void Append() { Formula.DqlAppend(); }
        public static void AppendLocked() { Formula.DqlAppendLocked(); }
        public static void Create() { Formula.DqlCreate(); }
        public static void TruncateAppend() { Formula.DqlTruncateAppend(); }
        public static void Update() { Formula.DqlUpdate(); }
        public static void UpdateLocked() { Formula.DqlUpdateLocked(); }
    }

    internal static class TSqlScriptGenerator
    {
        public static void CreateTable() { Formula.TSqlCreateTable(); }
        public static void InsertValues() { Formula.TSqlInsertValues(); }
        public static void MergeValues() { Formula.TSqlMergeValues(); }
        public static void SelectValues() { Formula.TSqlSelectValues(); }
        public static void SelectUnion() { Formula.TSqlSelectUnion(); }
        public static void UpdateValues() { Formula.TSqlUpdateValues(); }
    }

    internal static class PlSqlScriptGenerator
    {
        public static void CreateTable() { Formula.PlSqlCreateTable(); }
        public static void InsertValues() { Formula.PlSqlInsertValues(); }
        public static void MergeValues() { Formula.PlSqlMergeValues(); }
        public static void SelectValues() { Formula.PlSqlSelectValues(); }
        public static void SelectUnion() { Formula.PlSqlSelectUnion(); }
        public static void UpdateValues() { Formula.PlSqlUpdateValues(); }
    }

    internal static class MarkupScriptGenerator
    {
        public static void MarkdownTable() { Formula.MarkdownTable(); }
        public static void HtmlTable() { Formula.HtmlTable(); }
        public static void XmlValues() { Formula.XmlValues(); }
    }

    internal static class DaxScriptGenerator
    {
        public static void DataTable() { Formula.DaxDataTable(); }
    }
}
