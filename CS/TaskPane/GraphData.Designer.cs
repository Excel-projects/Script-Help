namespace ScriptHelp.TaskPane
{
    partial class GraphData
    {
        /// <summary> 
        /// Required designer variable.
        /// </summary>
        private System.ComponentModel.IContainer components = null;

        /// <summary> 
        /// Clean up any resources being used.
        /// </summary>
        /// <param name="disposing">true if managed resources should be disposed; otherwise, false.</param>
        protected override void Dispose(bool disposing)
        {
            if (disposing && (components != null))
            {
                components.Dispose();
            }
            base.Dispose(disposing);
        }

        #region Component Designer generated code

        /// <summary> 
        /// Required method for Designer support - do not modify 
        /// the contents of this method with the code editor.
        /// </summary>
        private void InitializeComponent()
        {
			System.Windows.Forms.DataVisualization.Charting.ChartArea chartArea1 = new System.Windows.Forms.DataVisualization.Charting.ChartArea();
			System.Windows.Forms.DataVisualization.Charting.Legend legend1 = new System.Windows.Forms.DataVisualization.Charting.Legend();
			System.Windows.Forms.DataVisualization.Charting.Series series1 = new System.Windows.Forms.DataVisualization.Charting.Series();
			System.Windows.Forms.DataGridViewCellStyle dataGridViewCellStyle1 = new System.Windows.Forms.DataGridViewCellStyle();
			this.dgvGraphData = new System.Windows.Forms.DataGridView();
			this.mnuToolbar = new System.Windows.Forms.ToolStrip();
			this.btnStart = new System.Windows.Forms.ToolStripButton();
			this.Rpie = new System.Windows.Forms.DataVisualization.Charting.Chart();
			this.dgvGraphDataResults = new System.Windows.Forms.DataGridView();
			this.picTable = new System.Windows.Forms.PictureBox();
			this.tableLayoutPanel1 = new System.Windows.Forms.TableLayoutPanel();
			this.tableLayoutPanel2 = new System.Windows.Forms.TableLayoutPanel();
			((System.ComponentModel.ISupportInitialize)(this.dgvGraphData)).BeginInit();
			this.mnuToolbar.SuspendLayout();
			((System.ComponentModel.ISupportInitialize)(this.Rpie)).BeginInit();
			((System.ComponentModel.ISupportInitialize)(this.dgvGraphDataResults)).BeginInit();
			((System.ComponentModel.ISupportInitialize)(this.picTable)).BeginInit();
			this.tableLayoutPanel1.SuspendLayout();
			this.tableLayoutPanel2.SuspendLayout();
			this.SuspendLayout();
			// 
			// dgvGraphData
			// 
			this.dgvGraphData.Anchor = ((System.Windows.Forms.AnchorStyles)((((System.Windows.Forms.AnchorStyles.Top | System.Windows.Forms.AnchorStyles.Bottom) 
            | System.Windows.Forms.AnchorStyles.Left) 
            | System.Windows.Forms.AnchorStyles.Right)));
			this.dgvGraphData.ColumnHeadersHeightSizeMode = System.Windows.Forms.DataGridViewColumnHeadersHeightSizeMode.AutoSize;
			this.dgvGraphData.Location = new System.Drawing.Point(279, 1120);
			this.dgvGraphData.Margin = new System.Windows.Forms.Padding(4, 5, 4, 5);
			this.dgvGraphData.Name = "dgvGraphData";
			this.dgvGraphData.RowHeadersWidth = 62;
			this.dgvGraphData.Size = new System.Drawing.Size(391, 34);
			this.dgvGraphData.TabIndex = 1;
			this.dgvGraphData.Visible = false;
			// 
			// mnuToolbar
			// 
			this.mnuToolbar.GripStyle = System.Windows.Forms.ToolStripGripStyle.Hidden;
			this.mnuToolbar.ImageScalingSize = new System.Drawing.Size(24, 24);
			this.mnuToolbar.Items.AddRange(new System.Windows.Forms.ToolStripItem[] {
            this.btnStart});
			this.mnuToolbar.Location = new System.Drawing.Point(0, 0);
			this.mnuToolbar.Name = "mnuToolbar";
			this.mnuToolbar.Padding = new System.Windows.Forms.Padding(0, 0, 3, 0);
			this.mnuToolbar.Size = new System.Drawing.Size(700, 34);
			this.mnuToolbar.TabIndex = 2;
			this.mnuToolbar.Text = "Toolbar";
			// 
			// btnStart
			// 
			this.btnStart.ForeColor = System.Drawing.Color.Black;
			this.btnStart.Image = global::ScriptHelp.Properties.Resources.Play;
			this.btnStart.ImageTransparentColor = System.Drawing.Color.Magenta;
			this.btnStart.Name = "btnStart";
			this.btnStart.Size = new System.Drawing.Size(76, 29);
			this.btnStart.Text = "Start";
			this.btnStart.ToolTipText = "Would you like to play a game?";
			this.btnStart.Click += new System.EventHandler(this.btnStart_Click);
			// 
			// Rpie
			// 
			chartArea1.Area3DStyle.Enable3D = true;
			chartArea1.Area3DStyle.LightStyle = System.Windows.Forms.DataVisualization.Charting.LightStyle.Realistic;
			chartArea1.Area3DStyle.WallWidth = 10;
			chartArea1.Name = "ChartArea1";
			this.Rpie.ChartAreas.Add(chartArea1);
			this.Rpie.Dock = System.Windows.Forms.DockStyle.Fill;
			legend1.Enabled = false;
			legend1.Name = "Legend1";
			this.Rpie.Legends.Add(legend1);
			this.Rpie.Location = new System.Drawing.Point(4, 5);
			this.Rpie.Margin = new System.Windows.Forms.Padding(4, 5, 4, 5);
			this.Rpie.Name = "Rpie";
			this.Rpie.Palette = System.Windows.Forms.DataVisualization.Charting.ChartColorPalette.None;
			series1.BorderColor = System.Drawing.Color.Silver;
			series1.ChartArea = "ChartArea1";
			series1.ChartType = System.Windows.Forms.DataVisualization.Charting.SeriesChartType.Doughnut;
			series1.Font = new System.Drawing.Font("Calibri", 8F);
			series1.LabelAngle = 30;
			series1.LabelForeColor = System.Drawing.Color.White;
			series1.Legend = "Legend1";
			series1.Name = "Series1";
			this.Rpie.Series.Add(series1);
			this.Rpie.Size = new System.Drawing.Size(692, 382);
			this.Rpie.TabIndex = 3;
			this.Rpie.Text = "chart1";
			// 
			// dgvGraphDataResults
			// 
			this.dgvGraphDataResults.AllowUserToAddRows = false;
			this.dgvGraphDataResults.AllowUserToDeleteRows = false;
			this.dgvGraphDataResults.AllowUserToResizeColumns = false;
			this.dgvGraphDataResults.AllowUserToResizeRows = false;
			dataGridViewCellStyle1.Alignment = System.Windows.Forms.DataGridViewContentAlignment.MiddleLeft;
			dataGridViewCellStyle1.BackColor = System.Drawing.SystemColors.Control;
			dataGridViewCellStyle1.Font = new System.Drawing.Font("Microsoft Sans Serif", 8F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
			dataGridViewCellStyle1.ForeColor = System.Drawing.Color.Black;
			dataGridViewCellStyle1.SelectionBackColor = System.Drawing.SystemColors.Highlight;
			dataGridViewCellStyle1.SelectionForeColor = System.Drawing.SystemColors.HighlightText;
			dataGridViewCellStyle1.WrapMode = System.Windows.Forms.DataGridViewTriState.True;
			this.dgvGraphDataResults.ColumnHeadersDefaultCellStyle = dataGridViewCellStyle1;
			this.dgvGraphDataResults.ColumnHeadersHeightSizeMode = System.Windows.Forms.DataGridViewColumnHeadersHeightSizeMode.AutoSize;
			this.dgvGraphDataResults.ColumnHeadersVisible = false;
			this.dgvGraphDataResults.Dock = System.Windows.Forms.DockStyle.Fill;
			this.dgvGraphDataResults.Enabled = false;
			this.dgvGraphDataResults.Location = new System.Drawing.Point(489, 5);
			this.dgvGraphDataResults.Margin = new System.Windows.Forms.Padding(4, 5, 4, 5);
			this.dgvGraphDataResults.Name = "dgvGraphDataResults";
			this.dgvGraphDataResults.RowHeadersVisible = false;
			this.dgvGraphDataResults.RowHeadersWidth = 62;
			this.dgvGraphDataResults.ScrollBars = System.Windows.Forms.ScrollBars.None;
			this.dgvGraphDataResults.Size = new System.Drawing.Size(201, 712);
			this.dgvGraphDataResults.TabIndex = 4;
			this.dgvGraphDataResults.TabStop = false;
			this.dgvGraphDataResults.CellEndEdit += new System.Windows.Forms.DataGridViewCellEventHandler(this.dgvGraphDataResults_CellEndEdit);
			this.dgvGraphDataResults.CellFormatting += new System.Windows.Forms.DataGridViewCellFormattingEventHandler(this.dgvGraphDataResults_CellFormatting);
			// 
			// picTable
			// 
			this.picTable.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
			this.picTable.Dock = System.Windows.Forms.DockStyle.Fill;
			this.picTable.Location = new System.Drawing.Point(4, 5);
			this.picTable.Margin = new System.Windows.Forms.Padding(4, 5, 4, 5);
			this.picTable.Name = "picTable";
			this.picTable.Size = new System.Drawing.Size(477, 712);
			this.picTable.TabIndex = 5;
			this.picTable.TabStop = false;
			// 
			// tableLayoutPanel1
			// 
			this.tableLayoutPanel1.ColumnCount = 1;
			this.tableLayoutPanel1.ColumnStyles.Add(new System.Windows.Forms.ColumnStyle(System.Windows.Forms.SizeType.Percent, 100F));
			this.tableLayoutPanel1.Controls.Add(this.Rpie, 0, 0);
			this.tableLayoutPanel1.Controls.Add(this.tableLayoutPanel2, 0, 1);
			this.tableLayoutPanel1.Dock = System.Windows.Forms.DockStyle.Fill;
			this.tableLayoutPanel1.Location = new System.Drawing.Point(0, 34);
			this.tableLayoutPanel1.Name = "tableLayoutPanel1";
			this.tableLayoutPanel1.RowCount = 2;
			this.tableLayoutPanel1.RowStyles.Add(new System.Windows.Forms.RowStyle(System.Windows.Forms.SizeType.Percent, 35F));
			this.tableLayoutPanel1.RowStyles.Add(new System.Windows.Forms.RowStyle(System.Windows.Forms.SizeType.Percent, 65F));
			this.tableLayoutPanel1.Size = new System.Drawing.Size(700, 1120);
			this.tableLayoutPanel1.TabIndex = 6;
			// 
			// tableLayoutPanel2
			// 
			this.tableLayoutPanel2.ColumnCount = 2;
			this.tableLayoutPanel2.ColumnStyles.Add(new System.Windows.Forms.ColumnStyle(System.Windows.Forms.SizeType.Percent, 70F));
			this.tableLayoutPanel2.ColumnStyles.Add(new System.Windows.Forms.ColumnStyle(System.Windows.Forms.SizeType.Percent, 30F));
			this.tableLayoutPanel2.Controls.Add(this.dgvGraphDataResults, 1, 0);
			this.tableLayoutPanel2.Controls.Add(this.picTable, 0, 0);
			this.tableLayoutPanel2.Dock = System.Windows.Forms.DockStyle.Fill;
			this.tableLayoutPanel2.Location = new System.Drawing.Point(3, 395);
			this.tableLayoutPanel2.Name = "tableLayoutPanel2";
			this.tableLayoutPanel2.RowCount = 1;
			this.tableLayoutPanel2.RowStyles.Add(new System.Windows.Forms.RowStyle(System.Windows.Forms.SizeType.Percent, 100F));
			this.tableLayoutPanel2.RowStyles.Add(new System.Windows.Forms.RowStyle(System.Windows.Forms.SizeType.Absolute, 20F));
			this.tableLayoutPanel2.Size = new System.Drawing.Size(694, 722);
			this.tableLayoutPanel2.TabIndex = 4;
			// 
			// GraphData
			// 
			this.AutoScaleDimensions = new System.Drawing.SizeF(9F, 20F);
			this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font;
			this.Controls.Add(this.tableLayoutPanel1);
			this.Controls.Add(this.mnuToolbar);
			this.Controls.Add(this.dgvGraphData);
			this.Margin = new System.Windows.Forms.Padding(4, 5, 4, 5);
			this.Name = "GraphData";
			this.Size = new System.Drawing.Size(700, 1154);
			((System.ComponentModel.ISupportInitialize)(this.dgvGraphData)).EndInit();
			this.mnuToolbar.ResumeLayout(false);
			this.mnuToolbar.PerformLayout();
			((System.ComponentModel.ISupportInitialize)(this.Rpie)).EndInit();
			((System.ComponentModel.ISupportInitialize)(this.dgvGraphDataResults)).EndInit();
			((System.ComponentModel.ISupportInitialize)(this.picTable)).EndInit();
			this.tableLayoutPanel1.ResumeLayout(false);
			this.tableLayoutPanel2.ResumeLayout(false);
			this.ResumeLayout(false);
			this.PerformLayout();

        }

        #endregion

        private System.Windows.Forms.DataGridView dgvGraphData;
        private System.Windows.Forms.ToolStrip mnuToolbar;
        private System.Windows.Forms.ToolStripButton btnStart;
        private System.Windows.Forms.DataVisualization.Charting.Chart Rpie;
        private System.Windows.Forms.DataGridView dgvGraphDataResults;
		private System.Windows.Forms.PictureBox picTable;
		private System.Windows.Forms.TableLayoutPanel tableLayoutPanel1;
		private System.Windows.Forms.TableLayoutPanel tableLayoutPanel2;
	}
}
