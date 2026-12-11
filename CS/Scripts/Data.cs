using System;
using System.IO;
using System.Data;
using System.Security.AccessControl;
using System.Windows.Forms;

namespace ScriptHelp.Scripts
{
    class Data
    {

        const string dataFolder = "App_Data";

        private static readonly JsonDataRepository repository = new JsonDataRepository();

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

            try
            {
                repository.Initialize(Properties.Settings.Default.App_PathLocalData);
            }
            catch (Exception ex)
            {
                ErrorHandler.DisplayMessage(ex);
            }
        }

        public static DataTable GetTable(string tableName)
        {
            return repository.GetTable(tableName);
        }

        public static void SaveTable(DataTable table)
        {
            repository.Save(table, Properties.Settings.Default.App_PathLocalData);
        }

        public static void AddGraphDataResult(string number, string color)
        {
            repository.AddGraphDataResult(number, color, Properties.Settings.Default.App_PathLocalData);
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
