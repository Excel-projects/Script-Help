Option Strict On
Option Explicit On

Imports System
Imports System.Collections
Imports System.Drawing
Imports System.Windows.Forms
Imports Excel = Microsoft.Office.Interop.Excel
Imports ScriptHelp.Scripts

Namespace TaskPane
    Public Class WorksheetList
        Inherits UserControl

        Private WithEvents imgXlSheetVisibility As ImageList
        Private components As System.ComponentModel.IContainer
        Private WithEvents mnuSetVisiblity As ContextMenuStrip
        Private WithEvents tmiVisible As ToolStripMenuItem
        Private WithEvents tmiHidden As ToolStripMenuItem
        Private WithEvents tmiVeryHidden As ToolStripMenuItem
        Private WithEvents lstWorksheets As ListView
        Private WithEvents columnHeader1 As ColumnHeader
        Private WithEvents ImageList1 As ImageList
        Private WithEvents ContextMenuStrip1 As ContextMenuStrip
        Private WithEvents ToolStripMenuItem1 As ToolStripMenuItem
        Private WithEvents ToolStripMenuItem2 As ToolStripMenuItem
        Private WithEvents ToolStripMenuItem3 As ToolStripMenuItem
        Private WithEvents tspWorksheetMenu As ToolStrip
        Private WithEvents tsbRefresh As ToolStripButton
        Private WithEvents toolStripSeparator1 As ToolStripSeparator
        Private WithEvents tsbSortAsc As ToolStripButton
        Private WithEvents tsbSortDesc As ToolStripButton
        Private ReadOnly listView As New ListView()

        Public Sub New()
            Dock = DockStyle.Fill
            listView.Dock = DockStyle.Fill
            listView.View = View.List
            listView.FullRowSelect = True
            Controls.Add(listView)
            AddHandler Load, AddressOf WorksheetList_Load
            AddHandler listView.SelectedIndexChanged, AddressOf ListView_SelectedIndexChanged
            AddHandler listView.MouseUp, AddressOf ListView_MouseUp
        End Sub

        Private Sub WorksheetList_Load(ByVal sender As Object, ByVal e As EventArgs)
            LoadList()
        End Sub

        Private Sub ListView_SelectedIndexChanged(ByVal sender As Object, ByVal e As EventArgs)
            If listView.SelectedItems.Count = 0 Then Return
            Try
                Dim sheet = DirectCast(Globals.ThisAddIn.Application.Worksheets(listView.SelectedItems(0).Text), Excel.Worksheet)
                sheet.Select(Type.Missing)
            Catch ex As Exception
                ErrorHandler.DisplayMessage(ex)
            End Try
        End Sub

        Private Sub ListView_MouseUp(ByVal sender As Object, ByVal e As MouseEventArgs)
            If e.Button <> MouseButtons.Right OrElse listView.SelectedItems.Count = 0 Then Return
            Dim menu As New ContextMenuStrip()
            menu.Items.Add("Visible", Nothing, Sub(s, a) SetVisibility(Excel.XlSheetVisibility.xlSheetVisible))
            menu.Items.Add("Hidden", Nothing, Sub(s, a) SetVisibility(Excel.XlSheetVisibility.xlSheetHidden))
            menu.Items.Add("Very Hidden", Nothing, Sub(s, a) SetVisibility(Excel.XlSheetVisibility.xlSheetVeryHidden))
            menu.Show(listView, e.Location)
        End Sub

        Private Sub SetVisibility(ByVal visibility As Excel.XlSheetVisibility)
            Try
                If listView.SelectedItems.Count = 0 Then Return
                Dim sheet = DirectCast(Globals.ThisAddIn.Application.Worksheets(listView.SelectedItems(0).Text), Excel.Worksheet)
                sheet.Visible = visibility
                LoadList()
            Catch ex As Exception
                ErrorHandler.DisplayMessage(ex)
            End Try
        End Sub

        Private Sub LoadList()
            Try
                listView.Items.Clear()
                For Each sheet As Excel.Worksheet In Globals.ThisAddIn.Application.ActiveWorkbook.Worksheets
                    listView.Items.Add(sheet.Name)
                Next
            Catch ex As Exception
                ErrorHandler.DisplayMessage(ex)
            End Try
        End Sub

        Private Sub InitializeComponent()
            Me.components = New System.ComponentModel.Container()
            Dim resources As System.ComponentModel.ComponentResourceManager = New System.ComponentModel.ComponentResourceManager(GetType(WorksheetList))
            Me.imgXlSheetVisibility = New System.Windows.Forms.ImageList(Me.components)
            Me.mnuSetVisiblity = New System.Windows.Forms.ContextMenuStrip(Me.components)
            Me.tmiVisible = New System.Windows.Forms.ToolStripMenuItem()
            Me.tmiHidden = New System.Windows.Forms.ToolStripMenuItem()
            Me.tmiVeryHidden = New System.Windows.Forms.ToolStripMenuItem()
            Me.lstWorksheets = New System.Windows.Forms.ListView()
            Me.columnHeader1 = CType(New System.Windows.Forms.ColumnHeader(), System.Windows.Forms.ColumnHeader)
            Me.ImageList1 = New System.Windows.Forms.ImageList(Me.components)
            Me.ContextMenuStrip1 = New System.Windows.Forms.ContextMenuStrip(Me.components)
            Me.ToolStripMenuItem1 = New System.Windows.Forms.ToolStripMenuItem()
            Me.ToolStripMenuItem2 = New System.Windows.Forms.ToolStripMenuItem()
            Me.ToolStripMenuItem3 = New System.Windows.Forms.ToolStripMenuItem()
            Me.tspWorksheetMenu = New System.Windows.Forms.ToolStrip()
            Me.tsbRefresh = New System.Windows.Forms.ToolStripButton()
            Me.toolStripSeparator1 = New System.Windows.Forms.ToolStripSeparator()
            Me.tsbSortAsc = New System.Windows.Forms.ToolStripButton()
            Me.tsbSortDesc = New System.Windows.Forms.ToolStripButton()
            Me.mnuSetVisiblity.SuspendLayout()
            Me.ContextMenuStrip1.SuspendLayout()
            Me.tspWorksheetMenu.SuspendLayout()
            Me.SuspendLayout()
            '
            'imgXlSheetVisibility
            '
            Me.imgXlSheetVisibility.ImageStream = CType(resources.GetObject("imgXlSheetVisibility.ImageStream"), System.Windows.Forms.ImageListStreamer)
            Me.imgXlSheetVisibility.TransparentColor = System.Drawing.Color.Transparent
            Me.imgXlSheetVisibility.Images.SetKeyName(0, "bullet_green.png")
            Me.imgXlSheetVisibility.Images.SetKeyName(1, "bullet_red.png")
            Me.imgXlSheetVisibility.Images.SetKeyName(2, "bullet_key.png")
            '
            'mnuSetVisiblity
            '
            Me.mnuSetVisiblity.ImageScalingSize = New System.Drawing.Size(24, 24)
            Me.mnuSetVisiblity.Items.AddRange(New System.Windows.Forms.ToolStripItem() {Me.tmiVisible, Me.tmiHidden, Me.tmiVeryHidden})
            Me.mnuSetVisiblity.Name = "contextMenuStrip1"
            Me.mnuSetVisiblity.Size = New System.Drawing.Size(182, 100)
            '
            'tmiVisible
            '
            Me.tmiVisible.Name = "tmiVisible"
            Me.tmiVisible.Size = New System.Drawing.Size(181, 32)
            Me.tmiVisible.Text = "Visible"
            '
            'tmiHidden
            '
            Me.tmiHidden.Name = "tmiHidden"
            Me.tmiHidden.Size = New System.Drawing.Size(181, 32)
            Me.tmiHidden.Text = "Hidden"
            '
            'tmiVeryHidden
            '
            Me.tmiVeryHidden.Name = "tmiVeryHidden"
            Me.tmiVeryHidden.Size = New System.Drawing.Size(181, 32)
            Me.tmiVeryHidden.Text = "Very Hidden"
            '
            'lstWorksheets
            '
            Me.lstWorksheets.Anchor = CType((((System.Windows.Forms.AnchorStyles.Top Or System.Windows.Forms.AnchorStyles.Bottom) _
            Or System.Windows.Forms.AnchorStyles.Left) _
            Or System.Windows.Forms.AnchorStyles.Right), System.Windows.Forms.AnchorStyles)
            Me.lstWorksheets.Columns.AddRange(New System.Windows.Forms.ColumnHeader() {Me.columnHeader1})
            Me.lstWorksheets.Font = New System.Drawing.Font("Microsoft Sans Serif", 9.75!, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
            Me.lstWorksheets.ForeColor = System.Drawing.Color.Black
            Me.lstWorksheets.FullRowSelect = True
            Me.lstWorksheets.GridLines = True
            Me.lstWorksheets.HeaderStyle = System.Windows.Forms.ColumnHeaderStyle.None
            Me.lstWorksheets.HideSelection = False
            Me.lstWorksheets.LabelWrap = False
            Me.lstWorksheets.Location = New System.Drawing.Point(0, 44)
            Me.lstWorksheets.Margin = New System.Windows.Forms.Padding(4, 5, 4, 5)
            Me.lstWorksheets.MultiSelect = False
            Me.lstWorksheets.Name = "lstWorksheets"
            Me.lstWorksheets.Size = New System.Drawing.Size(448, 1109)
            Me.lstWorksheets.TabIndex = 4
            Me.lstWorksheets.UseCompatibleStateImageBehavior = False
            Me.lstWorksheets.View = System.Windows.Forms.View.Details
            '
            'columnHeader1
            '
            Me.columnHeader1.Text = "Worksheet Name"
            Me.columnHeader1.Width = 500
            '
            'ImageList1
            '
            Me.ImageList1.ImageStream = CType(resources.GetObject("ImageList1.ImageStream"), System.Windows.Forms.ImageListStreamer)
            Me.ImageList1.TransparentColor = System.Drawing.Color.Transparent
            Me.ImageList1.Images.SetKeyName(0, "bullet_green.png")
            Me.ImageList1.Images.SetKeyName(1, "bullet_red.png")
            Me.ImageList1.Images.SetKeyName(2, "bullet_key.png")
            '
            'ContextMenuStrip1
            '
            Me.ContextMenuStrip1.ImageScalingSize = New System.Drawing.Size(24, 24)
            Me.ContextMenuStrip1.Items.AddRange(New System.Windows.Forms.ToolStripItem() {Me.ToolStripMenuItem1, Me.ToolStripMenuItem2, Me.ToolStripMenuItem3})
            Me.ContextMenuStrip1.Name = "contextMenuStrip1"
            Me.ContextMenuStrip1.Size = New System.Drawing.Size(182, 100)
            '
            'ToolStripMenuItem1
            '
            Me.ToolStripMenuItem1.Name = "ToolStripMenuItem1"
            Me.ToolStripMenuItem1.Size = New System.Drawing.Size(181, 32)
            Me.ToolStripMenuItem1.Text = "Visible"
            '
            'ToolStripMenuItem2
            '
            Me.ToolStripMenuItem2.Name = "ToolStripMenuItem2"
            Me.ToolStripMenuItem2.Size = New System.Drawing.Size(181, 32)
            Me.ToolStripMenuItem2.Text = "Hidden"
            '
            'ToolStripMenuItem3
            '
            Me.ToolStripMenuItem3.Name = "ToolStripMenuItem3"
            Me.ToolStripMenuItem3.Size = New System.Drawing.Size(181, 32)
            Me.ToolStripMenuItem3.Text = "Very Hidden"
            '
            'tspWorksheetMenu
            '
            Me.tspWorksheetMenu.GripStyle = System.Windows.Forms.ToolStripGripStyle.Hidden
            Me.tspWorksheetMenu.ImageScalingSize = New System.Drawing.Size(24, 24)
            Me.tspWorksheetMenu.Items.AddRange(New System.Windows.Forms.ToolStripItem() {Me.tsbRefresh, Me.toolStripSeparator1, Me.tsbSortAsc, Me.tsbSortDesc})
            Me.tspWorksheetMenu.Location = New System.Drawing.Point(0, 0)
            Me.tspWorksheetMenu.Name = "tspWorksheetMenu"
            Me.tspWorksheetMenu.Padding = New System.Windows.Forms.Padding(0, 0, 3, 0)
            Me.tspWorksheetMenu.Size = New System.Drawing.Size(450, 34)
            Me.tspWorksheetMenu.TabIndex = 5
            Me.tspWorksheetMenu.Text = "toolStrip1"
            '
            'tsbRefresh
            '
            Me.tsbRefresh.ForeColor = System.Drawing.Color.Black
            Me.tsbRefresh.ImageTransparentColor = System.Drawing.Color.Magenta
            Me.tsbRefresh.Name = "tsbRefresh"
            Me.tsbRefresh.Size = New System.Drawing.Size(79, 29)
            Me.tsbRefresh.Text = " Refresh"
            Me.tsbRefresh.ToolTipText = " Refresh the list of sheets and visibility type"
            '
            'toolStripSeparator1
            '
            Me.toolStripSeparator1.Name = "toolStripSeparator1"
            Me.toolStripSeparator1.Size = New System.Drawing.Size(6, 34)
            '
            'tsbSortAsc
            '
            Me.tsbSortAsc.ForeColor = System.Drawing.Color.Black
            Me.tsbSortAsc.ImageTransparentColor = System.Drawing.Color.Magenta
            Me.tsbSortAsc.Name = "tsbSortAsc"
            Me.tsbSortAsc.Size = New System.Drawing.Size(45, 29)
            Me.tsbSortAsc.Text = "A-Z"
            Me.tsbSortAsc.ToolTipText = "Sort the sheets by name in A-Z order"
            '
            'tsbSortDesc
            '
            Me.tsbSortDesc.AutoToolTip = False
            Me.tsbSortDesc.ForeColor = System.Drawing.Color.Black
            Me.tsbSortDesc.ImageTransparentColor = System.Drawing.Color.Magenta
            Me.tsbSortDesc.Name = "tsbSortDesc"
            Me.tsbSortDesc.Size = New System.Drawing.Size(45, 29)
            Me.tsbSortDesc.Text = "Z-A"
            Me.tsbSortDesc.ToolTipText = "Sort the sheets by name in Z-A order"
            '
            'WorksheetList
            '
            Me.Controls.Add(Me.lstWorksheets)
            Me.Controls.Add(Me.tspWorksheetMenu)
            Me.Name = "WorksheetList"
            Me.Size = New System.Drawing.Size(450, 1154)
            Me.mnuSetVisiblity.ResumeLayout(False)
            Me.ContextMenuStrip1.ResumeLayout(False)
            Me.tspWorksheetMenu.ResumeLayout(False)
            Me.tspWorksheetMenu.PerformLayout()
            Me.ResumeLayout(False)
            Me.PerformLayout()

        End Sub

        Private Sub tsbRefresh_Click(sender As Object, e As EventArgs) Handles tsbRefresh.Click

        End Sub

        Private Sub tsbSortAsc_Click(sender As Object, e As EventArgs) Handles tsbSortAsc.Click

        End Sub

        Private Sub tsbSortDesc_Click(sender As Object, e As EventArgs) Handles tsbSortDesc.Click

        End Sub
    End Class
End Namespace
