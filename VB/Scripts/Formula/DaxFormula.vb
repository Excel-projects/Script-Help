Option Strict Off
Option Explicit On

Imports System.Windows.Forms

Namespace Scripts
    Partial Public Class Formula

        Public Shared Sub DaxDataTable()
            Dim tbl As Excel.ListObject = Nothing
            Try
                If ErrorHandler.IsValidListObject(True) = False Then Return
                Cursor.Current = Cursors.WaitCursor
                tbl = Globals.ThisAddIn.Application.ActiveCell.ListObject
                If tbl.DataBodyRange Is Nothing Then
                    MessageBox.Show("The table must contain at least one data row.", "No action taken.", MessageBoxButtons.OK, MessageBoxIcon.Warning)
                    Return
                End If

                Dim definitions As New System.Collections.Generic.List(Of String)()
                Dim rows As New System.Collections.Generic.List(Of String)()
                For Each col As Excel.ListColumn In tbl.ListColumns
                    If col.Range.EntireColumn.Hidden Then Continue For
                    Dim dataType As String = "STRING"
                    Dim hasNumber As Boolean = False
                    Dim hasDate As Boolean = False
                    For Each cell As Excel.Range In col.DataBodyRange.Cells
                        If cell.Value2 Is Nothing Then Continue For
                        If TypeOf cell.Value2 Is String Then
                            If dataType <> "STRING" Then dataType = "STRING"
                        ElseIf TypeOf cell.Value2 Is Double OrElse TypeOf cell.Value2 Is Decimal Then
                            If TypeOf cell.Value Is DateTime Then
                                hasDate = True
                            Else
                                hasNumber = True
                            End If
                        End If
                    Next
                    If hasDate Then
                        dataType = "DATETIME"
                    ElseIf hasNumber Then
                        dataType = "DOUBLE"
                    End If
                    Dim header = col.Name.Replace(Convert.ToString(Chr(34)), Convert.ToString(Chr(34)) & Convert.ToString(Chr(34)))
                    definitions.Add("    " & Convert.ToString(Chr(34)) & header & Convert.ToString(Chr(34)) & ", " & dataType)
                Next

                If definitions.Count = 0 Then
                    MessageBox.Show("The table must contain at least one visible data column.", "No action taken.", MessageBoxButtons.OK, MessageBoxIcon.Warning)
                    Return
                End If

                Dim visibleRows As New System.Collections.Generic.List(Of Integer)()
                For i As Integer = 1 To tbl.DataBodyRange.Rows.Count
                    Dim rowRange = tbl.DataBodyRange.Rows(i)
                    If Not rowRange.EntireRow.Hidden Then visibleRows.Add(i)
                Next
                For Each rowIndex As Integer In visibleRows
                    Dim values As New System.Collections.Generic.List(Of String)()
                    For i As Integer = 1 To tbl.ListColumns.Count
                        Dim col = tbl.ListColumns(i)
                        If col.Range.EntireColumn.Hidden Then Continue For
                        Dim cell = DirectCast(col.DataBodyRange.Cells(rowIndex, 1), Excel.Range)
                        If cell.Value2 Is Nothing Then
                            values.Add("BLANK()")
                        ElseIf TypeOf cell.Value2 Is String Then
                            Dim text = Convert.ToString(cell.Value2).Replace(Convert.ToString(Chr(34)), Convert.ToString(Chr(34)) & Convert.ToString(Chr(34)))
                            values.Add(Convert.ToString(Chr(34)) & text & Convert.ToString(Chr(34)))
                        ElseIf TypeOf cell.Value Is DateTime Then
                            values.Add("dt" & Convert.ToString(Chr(34)) & Convert.ToDateTime(cell.Value).ToString("yyyy-MM-ddTHH:mm:ss") & Convert.ToString(Chr(34)))
                        ElseIf TypeOf cell.Value2 Is Boolean Then
                            values.Add(If(CBool(cell.Value2), "TRUE", "FALSE"))
                        Else
                            values.Add(Convert.ToString(cell.Value2, System.Globalization.CultureInfo.InvariantCulture))
                        End If
                    Next
                    rows.Add("    { " & String.Join(", ", values) & " }")
                Next

                Ribbon.AppVariables.FileType = "DAX"
                Ribbon.AppVariables.ScriptRange = Ribbon.GetCommentHeader("DAX DATATABLE", "//", "") & Environment.NewLine &
                    My.Settings.Table_ColumnTableAlias & " = DATATABLE(" & Environment.NewLine &
                    String.Join("," & Environment.NewLine, definitions) & "," & Environment.NewLine &
                    "    {" & Environment.NewLine & String.Join("," & Environment.NewLine, rows) & Environment.NewLine & "    }" & Environment.NewLine & ")"
            Catch ex As Exception
                ErrorHandler.DisplayMessage(ex)
            Finally
                Cursor.Current = Cursors.Arrow
                Ribbon.OpenScriptPane()
            End Try
        End Sub

    End Class

End Namespace
