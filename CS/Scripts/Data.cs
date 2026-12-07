using System;
using System.IO;
using System.Data;
using System.Linq;
using System.Security.AccessControl;
using System.Windows.Forms;

namespace ScriptHelp.Scripts
{
    class Data
    {

        const string dataFolder = "App_Data";

        public static DataTable TableAliasTable = new DataTable();
        public static DataTable DateFormatTable = new DataTable();
        public static DataTable TimeFormatTable = new DataTable();
        public static DataTable GraphDataTable = new DataTable();
        public static DataTable GraphDataResultsTable = new DataTable();

        public static void Initialize()
        {
            SetUserPath();
            Directory.CreateDirectory(Properties.Settings.Default.App_PathLocalData);

            string[] dataFiles = { "TableAlias.json", "DateFormat.json", "TimeFormat.json", "GraphData.json", "GraphDataResults.json" };
            foreach (string fileName in dataFiles)
            {
                string targetPath = Path.Combine(Properties.Settings.Default.App_PathLocalData, fileName);
                if (!File.Exists(targetPath))
                {
                    string sourcePath = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, dataFolder, fileName);
                    if (!File.Exists(sourcePath))
                    {
                        throw new FileNotFoundException("The default JSON data file was not found.", sourcePath);
                    }
                    if (!string.Equals(sourcePath, targetPath, StringComparison.OrdinalIgnoreCase))
                    {
                        File.Copy(sourcePath, targetPath);
                    }
                }
            }

            CreateTableAliasTable();
            CreateDateFormatTable();
            CreateTimeFormatTable();
            CreateGraphDataTable();
            CreateGraphDataResultsTable();
        }

        public static void SaveTable(DataTable table)
        {
            if (table == null || string.IsNullOrEmpty(table.TableName))
            {
                throw new ArgumentException("A named data table is required.", "table");
            }

            string json;
            switch (table.TableName)
            {
                case "TableAlias":
                    json = JsonTableData.Serialize<TableAliasRow>(table);
                    break;
                case "DateFormat":
                case "TimeFormat":
                    json = JsonTableData.Serialize<FormatRow>(table);
                    break;
                case "GraphData":
                    json = JsonTableData.Serialize<GraphDataRow>(table);
                    break;
                case "GraphDataResults":
                    json = JsonTableData.Serialize<GraphDataResultRow>(table);
                    break;
                default:
                    throw new InvalidDataException("Unknown data table: " + table.TableName);
            }

            string filePath = Path.Combine(Properties.Settings.Default.App_PathLocalData, table.TableName + ".json");
            string temporaryPath = filePath + "." + Guid.NewGuid().ToString("N") + ".tmp";
            try
            {
                File.WriteAllText(temporaryPath, json);
                if (File.Exists(filePath))
                {
                    File.Replace(temporaryPath, filePath, null);
                }
                else
                {
                    File.Move(temporaryPath, filePath);
                }
            }
            finally
            {
                if (File.Exists(temporaryPath))
                {
                    File.Delete(temporaryPath);
                }
            }
        }

        private static void LoadTable<T>(DataTable table, string tableName) where T : new()
        {
            string filePath = Path.Combine(Properties.Settings.Default.App_PathLocalData, tableName + ".json");
            JsonTableData.Load<T>(table, tableName, filePath);
        }

        public static void CreateTableAliasTable()
        {
            try
            {
                LoadTable<TableAliasRow>(TableAliasTable, "TableAlias");
                TableAliasTable.DefaultView.Sort = "TableName asc";
            }
            catch (Exception ex)
            {
                ErrorHandler.DisplayMessage(ex);
            }
        }

        public static void CreateDateFormatTable()
        {
            try
            {
                LoadTable<FormatRow>(DateFormatTable, "DateFormat");
                DateFormatTable.DefaultView.Sort = "FormatString asc";
            }
            catch (Exception ex)
            {
                ErrorHandler.DisplayMessage(ex);
            }
        }

        public static void CreateTimeFormatTable()
        {
            try
            {
                LoadTable<FormatRow>(TimeFormatTable, "TimeFormat");
                TimeFormatTable.DefaultView.Sort = "FormatString asc";
            }
            catch (Exception ex)
            {
                ErrorHandler.DisplayMessage(ex);
            }
        }

        public static void CreateGraphDataTable()
        {
            try
            {
                LoadTable<GraphDataRow>(GraphDataTable, "GraphData");
                GraphDataTable.DefaultView.Sort = "ORDR_NBR asc";
            }
            catch (Exception ex)
            {
                ErrorHandler.DisplayMessage(ex);
            }
        }

        public static void CreateGraphDataResultsTable()
        {
            try
            {
                LoadTable<GraphDataResultRow>(GraphDataResultsTable, "GraphDataResults");
            }
            catch (Exception ex)
            {
                ErrorHandler.DisplayMessage(ex);
            }
        }

        public static void AddGraphDataResult(string number, string color)
        {
            int nextResultId = GraphDataResultsTable.Rows.Count == 0
                ? 1
                : GraphDataResultsTable.AsEnumerable().Max(row => row.Field<int>("RESULT_ID")) + 1;
            GraphDataResultsTable.Rows.Add(nextResultId, number, color);
            SaveTable(GraphDataResultsTable);
        }

        public static void SetUserPath()
        {
            string userFilePath = string.Empty;
            try
            {
                if (System.Deployment.Application.ApplicationDeployment.IsNetworkDeployed)
                {
                    string localAppData = Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData);
                    userFilePath = Path.Combine(localAppData, AssemblyInfo.Copyright.Replace(" ", "_"), AssemblyInfo.Product, dataFolder);
                    System.IO.Directory.CreateDirectory(userFilePath);
                    DirectoryInfo info = new DirectoryInfo(userFilePath);
                    DirectorySecurity security = info.GetAccessControl();
                    security.AddAccessRule(new FileSystemAccessRule("Everyone", FileSystemRights.Modify, InheritanceFlags.ContainerInherit, PropagationFlags.None, AccessControlType.Allow));
                    security.AddAccessRule(new FileSystemAccessRule("Everyone", FileSystemRights.Modify, InheritanceFlags.ObjectInherit, PropagationFlags.None, AccessControlType.Allow));
                    info.SetAccessControl(security);

                }
                else
                {
                    userFilePath = System.IO.Path.Combine(AssemblyInfo.GetClickOnceLocation(), dataFolder);
                    //userFilePath = Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData);

                }
                Properties.Settings.Default.App_PathLocalData = userFilePath;

            }
            catch (Exception ex)
            {
                ErrorHandler.DisplayMessage(ex);

            }

        }

        public static void InsertRecord(DataTable tbl, string text)
        {
            string columnName = tbl.Columns[0].ColumnName;
            if (tbl.Select("[" + columnName + "] = '" + text.Replace("'", "''") + "'").Length == 0)
            {
                DialogResult dr = MessageBox.Show("Would you like to add '" + text + "' to the list?", "Add New Value", MessageBoxButtons.YesNo, MessageBoxIcon.Question);
                if (dr == DialogResult.Yes)
                {
                    tbl.Rows.Add(new object[] { text });
                    SaveTable(tbl);
                    tbl.DefaultView.Sort = columnName + " asc";
                }
            }
        }

    }
}
