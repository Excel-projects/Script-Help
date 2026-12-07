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
            ((System.ComponentModel.ISupportInitialize)(this.dgvGraphData)).BeginInit();
            this.mnuToolbar.SuspendLayout();
            ((System.ComponentModel.ISupportInitialize)(this.Rpie)).BeginInit();
            ((System.ComponentModel.ISupportInitialize)(this.dgvGraphDataResults)).BeginInit();
            ((System.ComponentModel.ISupportInitialize)(this.picTable)).BeginInit();
            this.SuspendLayout();
            // 
            // dgvGraphData
            // 
            this.dgvGraphData.Anchor = ((System.Windows.Forms.AnchorStyles)((((System.Windows.Forms.AnchorStyles.Top | System.Windows.Forms.AnchorStyles.Bottom) 
            | System.Windows.Forms.AnchorStyles.Left) 
            | System.Windows.Forms.AnchorStyles.Right)));
            this.dgvGraphData.ColumnHeadersHeightSizeMode = System.Windows.Forms.DataGridViewColumnHeadersHeightSizeMode.AutoSize;
            this.dgvGraphData.Location = new System.Drawing.Point(186, 728);
            this.dgvGraphData.Name = "dgvGraphData";
            this.dgvGraphData.RowHeadersWidth = 62;
            this.dgvGraphData.Size = new System.Drawing.Size(94, 22);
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
            this.mnuToolbar.Padding = new System.Windows.Forms.Padding(0, 0, 2, 0);
            this.mnuToolbar.Size = new System.Drawing.Size(300, 31);
            this.mnuToolbar.TabIndex = 2;
            this.mnuToolbar.Text = "Toolbar";
            // 
            // btnStart
            // 
            this.btnStart.ForeColor = System.Drawing.Color.Black;
            this.btnStart.Image = global::ScriptHelp.Properties.Resources.Play;
            this.btnStart.ImageTransparentColor = System.Drawing.Color.Magenta;
            this.btnStart.Name = "btnStart";
            this.btnStart.Size = new System.Drawing.Size(59, 28);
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
            legend1.Enabled = false;
            legend1.Name = "Legend1";
            this.Rpie.Legends.Add(legend1);
            this.Rpie.Location = new System.Drawing.Point(0, 28);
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
            this.Rpie.Size = new System.Drawing.Size(280, 281);
            this.Rpie.TabIndex = 3;
            this.Rpie.Text = "chart1";
            // 
            // dgvGraphDataResults
            // 
            this.dgvGraphDataResults.AllowUserToAddRows = false;
            this.dgvGraphDataResults.AllowUserToDeleteRows = false;
            this.dgvGraphDataResults.AllowUserToResizeColumns = false;
            this.dgvGraphDataResults.AllowUserToResizeRows = false;
            this.dgvGraphDataResults.Anchor = ((System.Windows.Forms.AnchorStyles)((((System.Windows.Forms.AnchorStyles.Top | System.Windows.Forms.AnchorStyles.Bottom) 
            | System.Windows.Forms.AnchorStyles.Left) 
            | System.Windows.Forms.AnchorStyles.Right)));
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
            this.dgvGraphDataResults.Enabled = false;
            this.dgvGraphDataResults.Location = new System.Drawing.Point(186, 327);
            this.dgvGraphDataResults.Name = "dgvGraphDataResults";
            this.dgvGraphDataResults.RowHeadersVisible = false;
            this.dgvGraphDataResults.RowHeadersWidth = 62;
            this.dgvGraphDataResults.ScrollBars = System.Windows.Forms.ScrollBars.None;
            this.dgvGraphDataResults.Size = new System.Drawing.Size(94, 400);
            this.dgvGraphDataResults.TabIndex = 4;
            this.dgvGraphDataResults.TabStop = false;
            this.dgvGraphDataResults.CellEndEdit += new System.Windows.Forms.DataGridViewCellEventHandler(this.dgvGraphDataResults_CellEndEdit);
            this.dgvGraphDataResults.CellFormatting += new System.Windows.Forms.DataGridViewCellFormattingEventHandler(this.dgvGraphDataResults_CellFormatting);
            // 
            // picTable
            // 
            this.picTable.Anchor = ((System.Windows.Forms.AnchorStyles)((((System.Windows.Forms.AnchorStyles.Top | System.Windows.Forms.AnchorStyles.Bottom) 
            | System.Windows.Forms.AnchorStyles.Left) 
            | System.Windows.Forms.AnchorStyles.Right)));
            this.picTable.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.picTable.Location = new System.Drawing.Point(0, 327);
            this.picTable.Name = "picTable";
            this.picTable.Size = new System.Drawing.Size(180, 423);
            this.picTable.TabIndex = 5;
            this.picTable.TabStop = false;
            // 
            // GraphData
            // 
            this.AutoScaleDimensions = new System.Drawing.SizeF(6F, 13F);
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font;
            this.Controls.Add(this.picTable);
            this.Controls.Add(this.dgvGraphDataResults);
            this.Controls.Add(this.Rpie);
            this.Controls.Add(this.mnuToolbar);
            this.Controls.Add(this.dgvGraphData);
            this.Name = "GraphData";
            this.Size = new System.Drawing.Size(300, 750);
            ((System.ComponentModel.ISupportInitialize)(this.dgvGraphData)).EndInit();
            this.mnuToolbar.ResumeLayout(false);
            this.mnuToolbar.PerformLayout();
            ((System.ComponentModel.ISupportInitialize)(this.Rpie)).EndInit();
            ((System.ComponentModel.ISupportInitialize)(this.dgvGraphDataResults)).EndInit();
            ((System.ComponentModel.ISupportInitialize)(this.picTable)).EndInit();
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
	}
}
