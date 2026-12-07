using System;
using System.Data;
using System.Windows.Forms;
using ScriptHelp.Scripts;

namespace ScriptHelp.TaskPane
{

    public partial class TableData : UserControl
    {
        public TableData()
        {
            InitializeComponent();
            try
            {
                dgvList.AutoGenerateColumns = true;
                string tableName = Ribbon.AppVariables.TableName;
                this.Text = "List of " + tableName;
                switch (tableName)
                {
                    case "TableAlias":
                        dgvList.DataSource = Data.TableAliasTable;
                        break;
                    case "DateFormat":
                        dgvList.DataSource = Data.DateFormatTable;
                        break;
                    case "TimeFormat":
                        dgvList.DataSource = Data.TimeFormatTable;
                        break;
                }
                this.dgvList.Columns[0].Width = dgvList.Width - 75;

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
                if (!this.Validate() || !dgvList.EndEdit())
                {
                    throw new InvalidOperationException("The current list edit could not be completed.");
                }

                DataTable table = dgvList.DataSource as DataTable;
                if (table == null)
                {
                    throw new InvalidOperationException("No lookup list is available to save.");
                }

                BindingContext[table].EndCurrentEdit();
                Data.SaveTable(table);
                table.AcceptChanges();
                Ribbon.ribbonref.InvalidateRibbon();

            }
            catch (Exception ex)
            {
                ErrorHandler.DisplayMessage(ex);
            }

        }

    }
}
