Option Strict Off
Option Explicit On

Imports System.Windows.Forms

Namespace Scripts
    Partial Public Class Formula

        Public Shared Sub DqlAppend()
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
                Dim afterWhere As Boolean = False

                For Each col As Excel.ListColumn In tbl.ListColumns
                    Select Case col.Name.IndexOfAny(New Char() {"["c, "]"c, """"c})
                        Case -1
                            Exit Select
                        Case Else
                            MessageBox.Show("Please remove one of these incorrect characters in a column header" + Environment.NewLine + " [ " + Environment.NewLine + " ] " + Environment.NewLine + """ " + Environment.NewLine + "Column Name: " + col.Name, "No action taken.", MessageBoxButtons.OK, MessageBoxIcon.Warning)
                            Return
                    End Select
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
                        Dim columnName As String = col.Name
                        Dim firstPart As String = columnName.Substring(0, columnName.LastIndexOf(" ") + 1)
                        If [String].Compare(firstPart.Trim(), "WHERE", True) = 0 Then
                            valuePrefix = """" + col.Name + " = "" & "
                            afterWhere = True
                        Else
                            If afterWhere = True Then
                                valuePrefix = """AND " + col.Name + " = "" & "
                            Else
                                valuePrefix = """APPEND " + col.Name + " = "" & "
                            End If
                        End If
                        If Ribbon.GetSqlDataType(col) = My.Settings.Column_TypeDate Then
                            formula += (Convert.ToString((Convert.ToString((Convert.ToString((Convert.ToString((Convert.ToString(valuePrefix & Convert.ToString("""DATE(")) & qt) + """ & ") & colRef) + " & """) & qt) + ", ") & qt) + My.Settings.Table_ColumnFormatDate) & qt) + ")"""
                        Else
                            formula += (Convert.ToString((Convert.ToString((Convert.ToString(valuePrefix & Convert.ToString("""")) & qt) + """ & ") & colRef) + " & """) & qt) + """"
                        End If
                    End If
                Next
                'replace NULL values with DQL format
                formula = (Convert.ToString("SUBSTITUTE(") & formula) + ", ""'" + My.Settings.Table_ColumnScriptNull + "', '" + My.Settings.Table_ColumnFormatDate + "'"", ""'nulldate'"")"
                formula = (Convert.ToString("SUBSTITUTE(") & formula) + ", ""'" + My.Settings.Table_ColumnScriptNull + "'"", ""nullstring"")"
                formula = (Convert.ToString("SUBSTITUTE(") & formula) + ", """ + My.Settings.Table_ColumnScriptNull + """, ""nullint"")"

                Dim whereCheck As String = String.Empty
                If afterWhere = False Then
                    whereCheck = " & "" WHERE "" "
                End If
                formula = (Convert.ToString(Convert.ToString((Convert.ToString("=""UPDATE ") & tableAlias) + " objects "" & ") & formula) & whereCheck) + " & CHAR(10) & ""GO """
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
                    Ribbon.AppVariables.FileType = "DQL"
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

        Public Shared Sub DqlAppendLocked()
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
                Dim afterWhere As Boolean = False
                Dim whereClause As String = String.Empty

                For Each col As Excel.ListColumn In tbl.ListColumns
                    Select Case col.Name.IndexOfAny(New Char() {"["c, "]"c, """"c})
                        Case -1
                            Exit Select
                        Case Else
                            MessageBox.Show("Please remove one of these incorrect characters in a column header" + Environment.NewLine + " [ " + Environment.NewLine + " ] " + Environment.NewLine + """ " + Environment.NewLine + "Column Name: " + col.Name, "No action taken.", MessageBoxButtons.OK, MessageBoxIcon.Warning)
                            Return
                    End Select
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
                        Dim columnName As String = col.Name
                        Dim firstPart As String = columnName.Substring(0, columnName.LastIndexOf(" ") + 1)
                        If [String].Compare(firstPart.Trim(), "WHERE", True) = 0 Then
                            valuePrefix = """" + col.Name + " = "" & "
                            afterWhere = True
                        Else
                            If afterWhere = True Then
                                valuePrefix = """AND " + col.Name + " = "" & "
                            Else
                                valuePrefix = """APPEND " + col.Name + " = "" & "
                            End If
                        End If
                        If Ribbon.GetSqlDataType(col) = My.Settings.Column_TypeDate Then
                            If afterWhere = True Then

                                whereClause += (Convert.ToString((Convert.ToString((Convert.ToString((Convert.ToString((Convert.ToString(valuePrefix & Convert.ToString("""DATE(")) & qt) + """ & ") & colRef) + " & """) & qt) + ", ") & qt) + My.Settings.Table_ColumnFormatDate) & qt) + ")"""
                            End If
                            formula += (Convert.ToString((Convert.ToString((Convert.ToString((Convert.ToString((Convert.ToString(valuePrefix & Convert.ToString("""DATE(")) & qt) + """ & ") & colRef) + " & """) & qt) + ", ") & qt) + My.Settings.Table_ColumnFormatDate) & qt) + ")"""
                        Else
                            If afterWhere = True Then
                                whereClause += (Convert.ToString((Convert.ToString((Convert.ToString(valuePrefix & Convert.ToString("""")) & qt) + """ & ") & colRef) + " & """) & qt) + """"
                            End If
                            formula += (Convert.ToString((Convert.ToString((Convert.ToString(valuePrefix & Convert.ToString("""")) & qt) + """ & ") & colRef) + " & """) & qt) + """"
                        End If
                    End If
                Next
                'replace NULL values with DQL format
                formula = (Convert.ToString("SUBSTITUTE(") & formula) + ", ""'" + My.Settings.Table_ColumnScriptNull + "', '" + My.Settings.Table_ColumnFormatDate + "'"", ""'nulldate'"")"
                formula = (Convert.ToString("SUBSTITUTE(") & formula) + ", ""'" + My.Settings.Table_ColumnScriptNull + "'"", ""nullstring"")"
                formula = (Convert.ToString("SUBSTITUTE(") & formula) + ", """ + My.Settings.Table_ColumnScriptNull + """, ""nullint"")"

                Dim whereCheck As String = String.Empty
                If afterWhere = False Then
                    MessageBox.Show("This update statement must have a WHERE clause.", "No action taken.", MessageBoxButtons.OK, MessageBoxIcon.Information)
                    whereCheck = " & "" WHERE "" "
                End If
                Dim formulaUnlock As String = (Convert.ToString((Convert.ToString("""UPDATE ") & tableAlias) + "(all) objects SET r_immutable_flag = 0 "" & ") & whereClause) + " & CHAR(10) & ""GO ""  & CHAR(10) & "
                Dim formulaLock As String = (Convert.ToString((Convert.ToString("""UPDATE ") & tableAlias) + "(all) objects SET r_immutable_flag = 1 "" & ") & whereClause) + " & CHAR(10) & ""GO """
                formula = Convert.ToString((Convert.ToString(Convert.ToString((Convert.ToString((Convert.ToString("=") & formulaUnlock) + """UPDATE ") & tableAlias) + "(all) objects "" & ") & formula) & whereCheck) + " & CHAR(10) & ""GO "" & CHAR(10) & ") & formulaLock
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
                    Ribbon.AppVariables.FileType = "DQL"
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

        Public Shared Sub DqlCreate()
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
                            formula = formula & Convert.ToString(" & CHAR(10) & "","" & ")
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
                        valuePrefix = """ SET " + col.Name + " = "" & "
                        If Ribbon.GetSqlDataType(col) = My.Settings.Column_TypeDate Then
                            formula += (Convert.ToString((Convert.ToString((Convert.ToString((Convert.ToString((Convert.ToString(valuePrefix & Convert.ToString("""DATE(")) & qt) + """ & ") & colRef) + " & """) & qt) + ", ") & qt) + My.Settings.Table_ColumnFormatDate) & qt) + ")"""
                        Else
                            formula += (Convert.ToString((Convert.ToString((Convert.ToString(valuePrefix & Convert.ToString("""")) & qt) + """ & ") & colRef) + " & """) & qt) + """"
                        End If
                    End If
                Next
                'replace NULL values with DQL format
                formula = (Convert.ToString("SUBSTITUTE(") & formula) + ", ""'" + My.Settings.Table_ColumnScriptNull + "', '" + My.Settings.Table_ColumnFormatDate + "'"", ""'nulldate'"")"
                formula = (Convert.ToString("SUBSTITUTE(") & formula) + ", ""'" + My.Settings.Table_ColumnScriptNull + "'"", ""nullstring"")"
                formula = (Convert.ToString("SUBSTITUTE(") & formula) + ", """ + My.Settings.Table_ColumnScriptNull + """, ""nullint"")"

                formula = (Convert.ToString((Convert.ToString("=""CREATE ") & tableAlias) + " objects "" & CHAR(10) & ") & formula) + " & ""; "" & CHAR(10) & ""GO """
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
                    Ribbon.AppVariables.FileType = "DQL"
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

        Public Shared Sub DqlTruncateAppend()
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
                Dim afterWhere As Boolean = False

                For Each col As Excel.ListColumn In tbl.ListColumns
                    Select Case col.Name.IndexOfAny(New Char() {"["c, "]"c, """"c})
                        Case -1
                            Exit Select
                        Case Else
                            MessageBox.Show("Please remove one of these incorrect characters in a column header" + Environment.NewLine + " [ " + Environment.NewLine + " ] " + Environment.NewLine + """ " + Environment.NewLine + "Column Name: " + col.Name, "No action taken.", MessageBoxButtons.OK, MessageBoxIcon.Warning)
                            Return
                    End Select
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
                        Dim columnName As String = col.Name
                        Dim firstPart As String = columnName.Substring(0, columnName.LastIndexOf(" ") + 1)
                        If [String].Compare(firstPart.Trim(), "WHERE", True) = 0 Then
                            valuePrefix = """" + col.Name + " = "" & "
                            afterWhere = True
                        Else
                            If afterWhere = True Then
                                valuePrefix = """AND " + col.Name + " = "" & "
                            Else
                                valuePrefix = """TRUNCATE " + col.Name + ", APPEND " + col.Name + " = "" & "
                            End If
                        End If
                        If Ribbon.GetSqlDataType(col) = My.Settings.Column_TypeDate Then
                            formula += (Convert.ToString((Convert.ToString((Convert.ToString((Convert.ToString((Convert.ToString(valuePrefix & Convert.ToString("""DATE(")) & qt) + """ & ") & colRef) + " & """) & qt) + ", ") & qt) + My.Settings.Table_ColumnFormatDate) & qt) + ")"""
                        Else
                            formula += (Convert.ToString((Convert.ToString((Convert.ToString(valuePrefix & Convert.ToString("""")) & qt) + """ & ") & colRef) + " & """) & qt) + """"
                        End If
                    End If
                Next
                'replace NULL values with DQL format
                formula = (Convert.ToString("SUBSTITUTE(") & formula) + ", ""'" + My.Settings.Table_ColumnScriptNull + "', '" + My.Settings.Table_ColumnFormatDate + "'"", ""'nulldate'"")"
                formula = (Convert.ToString("SUBSTITUTE(") & formula) + ", ""'" + My.Settings.Table_ColumnScriptNull + "'"", ""nullstring"")"
                formula = (Convert.ToString("SUBSTITUTE(") & formula) + ", """ + My.Settings.Table_ColumnScriptNull + """, ""nullint"")"

                Dim whereCheck As String = String.Empty
                If afterWhere = False Then
                    MessageBox.Show("This update statement must have a WHERE clause.", "No action taken.", MessageBoxButtons.OK, MessageBoxIcon.Information)
                    whereCheck = " & "" WHERE "" "
                End If
                formula = (Convert.ToString(Convert.ToString((Convert.ToString("=""UPDATE ") & tableAlias) + " objects "" & ") & formula) & whereCheck) + " & CHAR(10) & ""GO """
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
                    Ribbon.AppVariables.FileType = "DQL"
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

        Public Shared Sub DqlUpdate()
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
                Dim afterWhere As Boolean = False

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
                        Dim columnName As String = col.Name
                        Dim firstPart As String = columnName.Substring(0, columnName.LastIndexOf(" ") + 1)
                        If [String].Compare(firstPart.Trim(), "WHERE", True) = 0 Then
                            valuePrefix = """" + col.Name + " = "" & "
                            afterWhere = True
                        Else
                            If afterWhere = True Then
                                valuePrefix = """AND " + col.Name + " = "" & "
                            Else
                                valuePrefix = """SET " + col.Name + " = "" & "
                            End If
                        End If
                        If Ribbon.GetSqlDataType(col) = My.Settings.Column_TypeDate Then
                            formula += (Convert.ToString((Convert.ToString((Convert.ToString((Convert.ToString((Convert.ToString(valuePrefix & Convert.ToString("""DATE(")) & qt) + """ & ") & colRef) + " & """) & qt) + ", ") & qt) + My.Settings.Table_ColumnFormatDate) & qt) + ")"""
                        Else
                            formula += (Convert.ToString((Convert.ToString((Convert.ToString(valuePrefix & Convert.ToString("""")) & qt) + """ & ") & colRef) + " & """) & qt) + """"
                        End If
                    End If
                Next
                'replace NULL values with DQL format
                formula = (Convert.ToString("SUBSTITUTE(") & formula) + ", ""'" + My.Settings.Table_ColumnScriptNull + "', '" + My.Settings.Table_ColumnFormatDate + "'"", ""'nulldate'"")"
                formula = (Convert.ToString("SUBSTITUTE(") & formula) + ", ""'" + My.Settings.Table_ColumnScriptNull + "'"", ""nullstring"")"
                formula = (Convert.ToString("SUBSTITUTE(") & formula) + ", """ + My.Settings.Table_ColumnScriptNull + """, ""nullint"")"

                Dim whereCheck As String = String.Empty
                If afterWhere = False Then
                    whereCheck = " & "" WHERE "" "
                End If
                formula = (Convert.ToString(Convert.ToString((Convert.ToString("=""UPDATE ") & tableAlias) + " objects "" & ") & formula) & whereCheck) + " & CHAR(10) & ""GO """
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
                    Ribbon.AppVariables.FileType = "DQL"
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

        Public Shared Sub DqlUpdateLocked()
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
                Dim afterWhere As Boolean = False
                Dim whereClause As String = String.Empty

                For Each col As Excel.ListColumn In tbl.ListColumns
                    Select Case col.Name.IndexOfAny(New Char() {"["c, "]"c, """"c})
                        Case -1
                            Exit Select
                        Case Else
                            MessageBox.Show("Please remove one of these incorrect characters in a column header" + Environment.NewLine + " [ " + Environment.NewLine + " ] " + Environment.NewLine + """ " + Environment.NewLine + "Column Name: " + col.Name, "No action taken.", MessageBoxButtons.OK, MessageBoxIcon.Warning)
                            Return
                    End Select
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
                        Dim columnName As String = col.Name
                        Dim firstPart As String = columnName.Substring(0, columnName.LastIndexOf(" ") + 1)
                        If [String].Compare(firstPart.Trim(), "WHERE", True) = 0 Then
                            valuePrefix = """" + col.Name + " = "" & "
                            afterWhere = True
                        Else
                            If afterWhere = True Then
                                valuePrefix = """AND " + col.Name + " = "" & "
                            Else
                                valuePrefix = """SET " + col.Name + " = "" & "
                            End If
                        End If
                        If Ribbon.GetSqlDataType(col) = My.Settings.Column_TypeDate Then
                            If afterWhere = True Then

                                whereClause += (Convert.ToString((Convert.ToString((Convert.ToString((Convert.ToString((Convert.ToString(valuePrefix & Convert.ToString("""DATE(")) & qt) + """ & ") & colRef) + " & """) & qt) + ", ") & qt) + My.Settings.Table_ColumnFormatDate) & qt) + ")"""
                            End If
                            formula += (Convert.ToString((Convert.ToString((Convert.ToString((Convert.ToString((Convert.ToString(valuePrefix & Convert.ToString("""DATE(")) & qt) + """ & ") & colRef) + " & """) & qt) + ", ") & qt) + My.Settings.Table_ColumnFormatDate) & qt) + ")"""
                        Else
                            If afterWhere = True Then
                                whereClause += (Convert.ToString((Convert.ToString((Convert.ToString(valuePrefix & Convert.ToString("""")) & qt) + """ & ") & colRef) + " & """) & qt) + """"
                            End If
                            formula += (Convert.ToString((Convert.ToString((Convert.ToString(valuePrefix & Convert.ToString("""")) & qt) + """ & ") & colRef) + " & """) & qt) + """"
                        End If
                    End If
                Next
                'replace NULL values with DQL format
                formula = (Convert.ToString("SUBSTITUTE(") & formula) + ", ""'" + My.Settings.Table_ColumnScriptNull + "', '" + My.Settings.Table_ColumnFormatDate + "'"", ""'nulldate'"")"
                formula = (Convert.ToString("SUBSTITUTE(") & formula) + ", ""'" + My.Settings.Table_ColumnScriptNull + "'"", ""nullstring"")"
                formula = (Convert.ToString("SUBSTITUTE(") & formula) + ", """ + My.Settings.Table_ColumnScriptNull + """, ""nullint"")"

                Dim whereCheck As String = String.Empty
                If afterWhere = False Then
                    MessageBox.Show("This update statement must have a WHERE clause.", "No action taken.", MessageBoxButtons.OK, MessageBoxIcon.Information)
                    whereCheck = " & "" WHERE "" "
                End If
                Dim formulaUnlock As String = (Convert.ToString((Convert.ToString("""UPDATE ") & tableAlias) + "(all) objects SET r_immutable_flag = 0 "" & ") & whereClause) + " & CHAR(10) & ""GO ""  & CHAR(10) & "
                Dim formulaLock As String = (Convert.ToString((Convert.ToString("""UPDATE ") & tableAlias) + "(all) objects SET r_immutable_flag = 1 "" & ") & whereClause) + " & CHAR(10) & ""GO """
                formula = Convert.ToString((Convert.ToString(Convert.ToString((Convert.ToString((Convert.ToString("=") & formulaUnlock) + """UPDATE ") & tableAlias) + "(all) objects "" & ") & formula) & whereCheck) + " & CHAR(10) & ""GO "" & CHAR(10) & ") & formulaLock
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
                    Ribbon.AppVariables.FileType = "DQL"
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
