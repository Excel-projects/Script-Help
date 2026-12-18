Option Strict Off
Option Explicit On

Imports System.Windows.Forms

Namespace Scripts
    Partial Public Class Formula

        Public Shared Sub GithubTable()
            Dim tbl As Excel.ListObject = Nothing
            Dim sqlCol As Excel.ListColumn = Nothing
            Dim formula As String = String.Empty
            Try
                Cursor.Current = System.Windows.Forms.Cursors.WaitCursor
                Dim lastColumnName As String = My.Settings.Table_ColumnTableAlias
                Dim tableAlias As String = My.Settings.Table_ColumnTableAlias

                Dim sqlColName As String = My.Settings.Table_ColumnName
                tbl = Globals.ThisAddIn.Application.ActiveCell.ListObject
                sqlCol = tbl.ListColumns.Add()
                sqlCol.Name = lastColumnName
                Dim lastColumnIndex As Integer = tbl.Range.Columns.Count

                sqlCol.DataBodyRange.NumberFormat = "General"

                For Each col As Excel.ListColumn In tbl.ListColumns
                    If col.Name.IndexOfAny(New Char() {"["c, "]"c, """"c}) <> -1 Then
                        MessageBox.Show("Please remove one of these incorrect characters in a column header" + Environment.NewLine + " [ " + Environment.NewLine + " ] " + Environment.NewLine + """ " + Environment.NewLine + "Column Name: " + col.Name, "No action taken.", MessageBoxButtons.OK, MessageBoxIcon.Warning)
                        Return
                    End If
                    'DO NOTHING - because the column is hidden or the last column with the sql script
                    If col.Name = lastColumnName Or col.Range.EntireColumn.Hidden Then
                    Else
                        If Not String.IsNullOrEmpty(formula) Then
                            formula = formula & Convert.ToString(" & ""|"" & ")
                        End If
                        formula += Ribbon.GetColumnFormat(col).ToString()
                    End If
                Next
                formula = (Convert.ToString("=""" + "|" + """ & ") & formula) + " & ""|"""
                lastColumnName = sqlColName
                ' maximum header characters are 255
                tbl.HeaderRowRange(lastColumnIndex).Value2 = lastColumnName

                Try
                    sqlCol.DataBodyRange.SpecialCells(Excel.XlCellType.xlCellTypeVisible).Rows.Formula = formula
                    sqlCol.Range.Columns.AutoFit()
                    sqlCol.Range.HorizontalAlignment = Excel.Constants.xlLeft
                    sqlCol.DataBodyRange.Copy()
                    Ribbon.AppVariables.FileType = "TXT"
                    Dim headerColumn As String = Ribbon.ConcatenateColumnNames(tbl.Range, String.Empty, "|", "") + "|" + Environment.NewLine
                    Dim headerSeparator As String = "|:" + New [String]("-"c, 10)
                    Dim headerLine As String = New System.Text.StringBuilder(headerSeparator.Length * lastColumnIndex).Insert(0, headerSeparator, lastColumnIndex).ToString().Substring(0, ((headerSeparator.Length * lastColumnIndex) - (headerSeparator.Length - 1))) + Environment.NewLine
                    Ribbon.AppVariables.ScriptRange = Convert.ToString(headerColumn & headerLine) & DirectCast(Clipboard.GetData(DataFormats.Text), String)
                    Ribbon.AppVariables.ScriptRange = Ribbon.AppVariables.ScriptRange.Replace("""", [String].Empty)

                Catch generatedExceptionName As System.Runtime.InteropServices.COMException
                    Ribbon.AppVariables.ScriptRange = Convert.ToString("There was an issue creating the Excel formula." + Environment.NewLine + Environment.NewLine + "Formula: " + Environment.NewLine) & formula

                End Try

            Catch generatedExceptionName As System.OutOfMemoryException
                MessageBox.Show("The amount of records is too big", "No action taken.", MessageBoxButtons.OK, MessageBoxIcon.Information)

            Catch ex As Exception
                ErrorHandler.DisplayMessage(ex)

            Finally
                Cursor.Current = System.Windows.Forms.Cursors.Arrow
                If tbl IsNot Nothing Then
                    'Marshal.ReleaseComObject(tbl)
                End If
                If sqlCol IsNot Nothing Then
                    'Marshal.ReleaseComObject(sqlCol)
                End If
                Ribbon.OpenScriptPane()
                Logging.InsertRecordInfo(False, formula)
            End Try

        End Sub

        Public Shared Sub HtmlTable()
            Dim tbl As Excel.ListObject = Nothing
            Dim sqlCol As Excel.ListColumn = Nothing
            Dim formula As String = String.Empty
            Try
                Dim lastColumnName As String = My.Settings.Table_ColumnTableAlias
                Dim tableAlias As String = My.Settings.Table_ColumnTableAlias
                Dim sqlColName As String = String.Empty
                Dim columnCount As Integer = 0

                sqlColName = My.Settings.Table_ColumnName
                tbl = Globals.ThisAddIn.Application.ActiveCell.ListObject
                Dim lastColumnIndex As Integer = tbl.Range.Columns.Count
                sqlCol = tbl.ListColumns(lastColumnIndex)
                If sqlCol.Name = sqlColName Then
                    lastColumnName = sqlCol.Name
                Else
                    sqlCol = tbl.ListColumns.Add()
                    sqlCol.Name = lastColumnName
                    lastColumnIndex = tbl.Range.Columns.Count
                End If

                sqlCol.DataBodyRange.NumberFormat = "General"
                Dim qt As String = String.Empty

                For Each col As Excel.ListColumn In tbl.ListColumns
                    If col.Name.IndexOfAny(New Char() {"["c, "]"c, """"c}) <> -1 Then
                        MessageBox.Show("Please remove one of these incorrect characters in a column header" + Environment.NewLine + " [ " + Environment.NewLine + " ] " + Environment.NewLine + """ " + Environment.NewLine + "Column Name: " + col.Name, "No action taken.", MessageBoxButtons.OK, MessageBoxIcon.Warning)
                        Return
                    End If
                    'DO NOTHING - because the column is hidden or the last column with the sql script
                    If col.Name = lastColumnName Or col.Range.EntireColumn.Hidden Then
                    Else
                        If Not String.IsNullOrEmpty(formula) Then
                            formula = formula & Convert.ToString(" & "" "" & ")
                        End If
                        If columnCount = 0 Then
                            Ribbon.AppVariables.FirstColumnName = col.Name
                        End If
                        columnCount += 1
                        qt = String.Empty
                        ' Ribbon.ApplyTextQuotes(col);
                        Dim colRef As String = Ribbon.GetColumnFormat(col).ToString()
                        colRef = colRef.Replace("'", "''")
                        colRef = colRef.Replace("#", "'#")
                        colRef = (Convert.ToString(Convert.ToString((Convert.ToString((Convert.ToString("SUBSTITUTE(") & colRef) + ", " + """") & qt) + """, """) & qt) & qt) + """)"

                        Dim valuePrefix As String = String.Empty
                        Dim valueSuffix As String = String.Empty
                        Dim columnName As String = col.Name.ToLower()
                        Dim firstPart As String = columnName.Substring(0, columnName.LastIndexOf(" ") + 1)

                        valuePrefix = " CHAR(10) & ""<td>"" & "
                        valueSuffix = " & ""</td>"" "
                        formula += Convert.ToString((Convert.ToString((Convert.ToString((Convert.ToString(valuePrefix & Convert.ToString("""")) & qt) + """ & ") & colRef) + " & """) & qt) + """") & valueSuffix
                    End If
                Next

                Dim nullValue As String = My.Settings.Table_ColumnScriptNull
                formula = (Convert.ToString((Convert.ToString((Convert.ToString("SUBSTITUTE(") & formula) + ", ""'") & nullValue) + "'"", """) & nullValue) + """)"
                formula = (Convert.ToString("=""<tr> "" & ") & formula) + " & CHAR(10) & ""</tr> """
                tbl.ShowTotals = False
                lastColumnName = sqlColName
                ' maximum header characters are 255
                tbl.HeaderRowRange(lastColumnIndex).Value2 = lastColumnName

                Try
                    sqlCol.DataBodyRange.SpecialCells(Excel.XlCellType.xlCellTypeVisible).Rows.Formula = formula
                    sqlCol.Range.Columns.AutoFit()
                    sqlCol.Range.HorizontalAlignment = Excel.Constants.xlLeft
                    sqlCol.Range.WrapText = True
                    sqlCol.DataBodyRange.Copy()
                    Ribbon.AppVariables.FileType = "XML"
                    Ribbon.AppVariables.ScriptRange = DirectCast(Clipboard.GetData(DataFormats.Text), String)
                    Ribbon.AppVariables.ScriptRange = Ribbon.AppVariables.ScriptRange.Replace("""", [String].Empty)
                    Ribbon.AppVariables.ScriptRange = "<table>" + Environment.NewLine + "<tr>" + Environment.NewLine + Ribbon.ConcatenateColumnNames(tbl.Range, "", "<th>", "</th>", Environment.NewLine) + Environment.NewLine + "</tr>" + Environment.NewLine + Ribbon.AppVariables.ScriptRange + "</table>"

                Catch generatedExceptionName As System.Runtime.InteropServices.COMException
                    Ribbon.AppVariables.ScriptRange = Convert.ToString("There was an issue creating the Excel formula." + Environment.NewLine + Environment.NewLine + "Formula: " + Environment.NewLine) & formula

                End Try

            Catch generatedExceptionName As System.OutOfMemoryException
                MessageBox.Show("The amount of records is too big", "No action taken.", MessageBoxButtons.OK, MessageBoxIcon.Information)

            Catch ex As Exception
                ErrorHandler.DisplayMessage(ex)

            Finally
                Cursor.Current = System.Windows.Forms.Cursors.Arrow
                If tbl IsNot Nothing Then
                    'Marshal.ReleaseComObject(tbl)
                End If
                If sqlCol IsNot Nothing Then
                    'Marshal.ReleaseComObject(sqlCol)
                End If
                Ribbon.OpenScriptPane()
                Logging.InsertRecordInfo(False, formula)
            End Try

        End Sub

        Public Shared Sub XmlValues()
            Dim tbl As Excel.ListObject = Nothing
            Dim sqlCol As Excel.ListColumn = Nothing
            Dim formula As String = String.Empty
            Try
                Dim lastColumnName As String = My.Settings.Table_ColumnTableAlias
                Dim tableAlias As String = My.Settings.Table_ColumnTableAlias
                Dim sqlColName As String = String.Empty
                Dim columnCount As Integer = 0

                sqlColName = My.Settings.Table_ColumnName
                tbl = Globals.ThisAddIn.Application.ActiveCell.ListObject
                Dim lastColumnIndex As Integer = tbl.Range.Columns.Count
                sqlCol = tbl.ListColumns(lastColumnIndex)
                If sqlCol.Name = sqlColName Then
                    lastColumnName = sqlCol.Name
                Else
                    sqlCol = tbl.ListColumns.Add()
                    sqlCol.Name = lastColumnName
                    lastColumnIndex = tbl.Range.Columns.Count
                End If

                sqlCol.DataBodyRange.NumberFormat = "General"
                Dim qt As String = String.Empty

                For Each col As Excel.ListColumn In tbl.ListColumns
                    If col.Name.IndexOfAny(New Char() {"["c, "]"c, """"c}) <> -1 Then
                        MessageBox.Show("Please remove one of these incorrect characters in a column header" + Environment.NewLine + " [ " + Environment.NewLine + " ] " + Environment.NewLine + """ " + Environment.NewLine + "Column Name: " + col.Name, "No action taken.", MessageBoxButtons.OK, MessageBoxIcon.Warning)
                        Return
                    End If
                    'DO NOTHING - because the column is hidden or the last column with the sql script
                    If col.Name = lastColumnName Or col.Range.EntireColumn.Hidden Then
                    Else
                        If Not String.IsNullOrEmpty(formula) Then
                            formula = formula & Convert.ToString(" & "" "" & ")
                        End If
                        If columnCount = 0 Then
                            Ribbon.AppVariables.FirstColumnName = col.Name
                        End If
                        columnCount += 1
                        qt = Ribbon.ApplyTextQuotes(col)
                        Dim colRef As String = Ribbon.GetColumnFormat(col).ToString()
                        colRef = colRef.Replace("'", "''")
                        colRef = colRef.Replace("#", "'#")
                        colRef = (Convert.ToString(Convert.ToString((Convert.ToString((Convert.ToString("SUBSTITUTE(") & colRef) + ", " + """") & qt) + """, """) & qt) & qt) + """)"

                        Dim valuePrefix As String = String.Empty
                        Dim valueSuffix As String = String.Empty
                        Dim columnName As String = col.Name.ToLower()
                        Dim firstPart As String = columnName.Substring(0, columnName.LastIndexOf(" ") + 1)

                        valuePrefix = (Convert.ToString(" CHAR(10) & ""<") & columnName) + ">"" & "
                        valueSuffix = (Convert.ToString(" & ""</") & columnName) + ">"" "
                        formula += Convert.ToString((Convert.ToString((Convert.ToString((Convert.ToString(valuePrefix & Convert.ToString("""")) & qt) + """ & ") & colRef) + " & """) & qt) + """") & valueSuffix
                    End If
                Next

                Dim nullValue As String = My.Settings.Table_ColumnScriptNull
                formula = (Convert.ToString((Convert.ToString((Convert.ToString("SUBSTITUTE(") & formula) + ", ""'") & nullValue) + "'"", """) & nullValue) + """)"
                formula = (Convert.ToString("=""<row> "" & ") & formula) + " & CHAR(10) & ""</row> """
                tbl.ShowTotals = False
                lastColumnName = sqlColName
                ' maximum header characters are 255
                tbl.HeaderRowRange(lastColumnIndex).Value2 = lastColumnName
                Try
                    sqlCol.DataBodyRange.SpecialCells(Excel.XlCellType.xlCellTypeVisible).Rows.Formula = formula
                    sqlCol.Range.Columns.AutoFit()
                    sqlCol.Range.HorizontalAlignment = Excel.Constants.xlLeft
                    sqlCol.Range.WrapText = True
                    sqlCol.DataBodyRange.Copy()
                    Ribbon.AppVariables.FileType = "XML"
                    Ribbon.AppVariables.ScriptRange = DirectCast(Clipboard.GetData(DataFormats.Text), String)
                    Ribbon.AppVariables.ScriptRange = Ribbon.AppVariables.ScriptRange.Replace("""", [String].Empty)
                Catch generatedExceptionName As System.Runtime.InteropServices.COMException
                    Ribbon.AppVariables.ScriptRange = Convert.ToString("There was an issue creating the Excel formula." + Environment.NewLine + Environment.NewLine + "Formula: " + Environment.NewLine) & formula

                End Try
            Catch generatedExceptionName As System.OutOfMemoryException
                MessageBox.Show("The amount of records is too big", "No action taken.", MessageBoxButtons.OK, MessageBoxIcon.Information)

            Catch ex As Exception
                ErrorHandler.DisplayMessage(ex)

            Finally
                Cursor.Current = System.Windows.Forms.Cursors.Arrow
                If tbl IsNot Nothing Then
                    'Marshal.ReleaseComObject(tbl)
                End If
                If sqlCol IsNot Nothing Then
                    'Marshal.ReleaseComObject(sqlCol)
                End If
                Ribbon.OpenScriptPane()
                Logging.InsertRecordInfo(False, formula)
            End Try

        End Sub

    End Class

End Namespace
