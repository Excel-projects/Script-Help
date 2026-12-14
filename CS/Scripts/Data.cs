using System;
using System.IO;
using System.Data;
using System.Security.AccessControl;
using System.Security.Principal;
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
            bool isNetworkDeployed = System.Deployment.Application.ApplicationDeployment.IsNetworkDeployed;
            string userFilePath;
            if (isNetworkDeployed)
            {
                string localAppData = Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData);
                userFilePath = Path.Combine(localAppData, AssemblyInfo.Copyright.Replace(" ", "_"), AssemblyInfo.Product, dataFolder);
            }
            else
            {
                userFilePath = Path.Combine(AssemblyInfo.GetClickOnceLocation(), dataFolder);
            }

            Directory.CreateDirectory(userFilePath);
            if (isNetworkDeployed)
            {
                DirectoryInfo info = new DirectoryInfo(userFilePath);
                DirectorySecurity security = info.GetAccessControl();
                SecurityIdentifier currentUserSid = WindowsIdentity.GetCurrent().User;
                if (currentUserSid == null)
                {
                    throw new InvalidOperationException("Unable to determine the current user's security identifier.");
                }

                SecurityIdentifier everyoneSid = new SecurityIdentifier(WellKnownSidType.WorldSid, null);
                AuthorizationRuleCollection existingRules = security.GetAccessRules(true, false, typeof(SecurityIdentifier));
                foreach (FileSystemAccessRule rule in existingRules)
                {
                    if (everyoneSid.Equals(rule.IdentityReference) && rule.AccessControlType == AccessControlType.Allow)
                    {
                        security.RemoveAccessRuleSpecific(rule);
                    }
                }

                security.AddAccessRule(new FileSystemAccessRule(
                    currentUserSid,
                    FileSystemRights.Modify,
                    InheritanceFlags.ContainerInherit | InheritanceFlags.ObjectInherit,
                    PropagationFlags.None,
                    AccessControlType.Allow));
                info.SetAccessControl(security);
            }

            ValidateDirectoryWritable(userFilePath);
            Properties.Settings.Default.App_PathLocalData = userFilePath;
        }

        private static void ValidateDirectoryWritable(string directoryPath)
        {
            string probePath = Path.Combine(directoryPath, ".write-test-" + Guid.NewGuid().ToString("N") + ".tmp");
            try
            {
                try
                {
                    using (FileStream stream = new FileStream(probePath, FileMode.CreateNew, FileAccess.Write, FileShare.None))
                    {
                        stream.WriteByte(0);
                    }
                }
                finally
                {
                    if (File.Exists(probePath))
                    {
                        File.Delete(probePath);
                    }
                }
            }
            catch (UnauthorizedAccessException ex)
            {
                throw new UnauthorizedAccessException("The application data directory is not writable: " + directoryPath, ex);
            }
            catch (IOException ex)
            {
                throw new IOException("Unable to validate write access to the application data directory: " + directoryPath, ex);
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
