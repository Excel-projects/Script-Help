using System;
using System.Data;
using System.Windows.Forms;
using ScriptHelp.Scripts;

namespace ScriptHelp.TaskPane
{
	public partial class GraphData : UserControl
	{

		public int MyRandomNumber;

		public GraphData()
		{
			InitializeComponent();
			try
			{
				this.Rpie.Series[0].XValueMember = "NBR_VALUE";
				this.Rpie.Series[0].YValueMembers = "VALUE";
				this.Rpie.DataSource = Data.GetTable("GraphData");
				this.Rpie.DataBind();

				foreach (DataRow row in Data.GetTable("GraphData").Rows)
				{
					int orderNbr = Convert.ToInt32(row["ORDR_NBR"].ToString());
					orderNbr = orderNbr - 1;
					System.Drawing.Color c = System.Drawing.ColorTranslator.FromHtml(row["COLOR_ID"].ToString());
					this.Rpie.Series[0].Points[orderNbr].Color = c;
					Application.DoEvents();
				}
				RefreshResultsToGrid();
                this.picTable.BackgroundImage = ScriptHelp.Properties.Resources.table;
                
            }
			catch (Exception ex)
			{
				ErrorHandler.DisplayMessage(ex);
			}
		}

		private void btnStart_Click(object sender, EventArgs e)
		{
			try
			{
				int totalNbr = Data.GetTable("GraphData").Rows.Count;
				if (totalNbr == 0)
				{
					return;
				}

				System.Windows.Forms.Cursor.Current = System.Windows.Forms.Cursors.WaitCursor;
				this.btnStart.Enabled = false;
				this.Rpie.Series[0].Points[MyRandomNumber]["Exploded"] = "False";
				Random random = new Random();
				MyRandomNumber = random.Next(totalNbr);
				for (int i = 0; i < MyRandomNumber + 100; i++)
				{
					this.Rpie.Series[0]["PieStartAngle"] = i.ToString();
					Application.DoEvents();
				}
				InsertResultsToDataTable();
				RefreshResultsToGrid();

			}
			catch (Exception ex)
			{
				ErrorHandler.DisplayMessage(ex);
			}
			finally
			{
				this.btnStart.Enabled = true;
				System.Windows.Forms.Cursor.Current = System.Windows.Forms.Cursors.Default;
				if (MyRandomNumber >= 0 && MyRandomNumber < this.Rpie.Series[0].Points.Count)
				{
					this.Rpie.Series[0].Points[MyRandomNumber]["Exploded"] = "True";
				}

			}

		}

		private void dgvGraphDataResults_CellFormatting(object sender, DataGridViewCellFormattingEventArgs e)
		{
			try
			{
				DataGridView dgv = sender as DataGridView;
				if (dgv.Columns[e.ColumnIndex].Name.Equals("COLOR_ID") && e.Value != null)
				{
					e.CellStyle.BackColor = System.Drawing.ColorTranslator.FromHtml(e.Value.ToString());
					dgv.Rows[e.RowIndex].DefaultCellStyle.BackColor = System.Drawing.ColorTranslator.FromHtml(e.Value.ToString());
				}

			}
			catch (Exception ex)
			{
				ErrorHandler.DisplayMessage(ex);
			}
		}

		private void dgvGraphDataResults_CellEndEdit(object sender, DataGridViewCellEventArgs e)
		{
			dgvGraphDataResults.Invalidate();
		}

		private void InsertResultsToDataTable()
		{
			try
			{
				string number = this.Rpie.Series[0].Points[MyRandomNumber].AxisLabel.ToString();
				string color = System.Drawing.ColorTranslator.ToHtml(this.Rpie.Series[0].Points[MyRandomNumber].Color);
				Data.AddGraphDataResult(number, color);
			}
			catch (Exception ex)
			{
				ErrorHandler.DisplayMessage(ex);
			}
		}

		private void RefreshResultsToGrid()
		{
			try
			{
				DataTable graphResults = Data.GetTable("GraphDataResults");
				graphResults.DefaultView.Sort = "[RESULT_ID] DESC";
				dgvGraphDataResults.DataSource = graphResults.DefaultView;
				dgvGraphDataResults.AutoGenerateColumns = false;
				dgvGraphDataResults.Columns.Clear();
				dgvGraphDataResults.AllowUserToAddRows = false;

				DataGridViewTextBoxColumn txtResultColor = new DataGridViewTextBoxColumn();
				txtResultColor.Width = 0;
				txtResultColor.DataPropertyName = "COLOR_ID";
				txtResultColor.Name = "COLOR_ID";
				txtResultColor.Visible = false;
				dgvGraphDataResults.Columns.Add(txtResultColor);

				DataGridViewTextBoxColumn txtResultNumber = new DataGridViewTextBoxColumn();
				txtResultNumber.Width = 100;
				txtResultNumber.DataPropertyName = "NBR_VALUE";
				txtResultNumber.Name = "NBR_VALUE";
				txtResultNumber.HeaderText = "Results";
				txtResultNumber.Visible = true;
				txtResultNumber.ReadOnly = true;
				dgvGraphDataResults.Columns.Add(txtResultNumber);

				dgvGraphDataResults.Columns[1].DefaultCellStyle.ForeColor = System.Drawing.Color.White;
				dgvGraphDataResults.CellFormatting += dgvGraphDataResults_CellFormatting;
				dgvGraphDataResults.CellEndEdit += dgvGraphDataResults_CellEndEdit;

			}
			catch (Exception ex)
			{
				ErrorHandler.DisplayMessage(ex);
			}

		}

	}
}
