Option Strict On
Option Explicit On

Imports System
Imports System.Collections.Generic
Imports System.Data
Imports System.IO
Imports System.Web.Script.Serialization

Namespace Scripts
    Friend Class JsonDataRepository
        Private ReadOnly serializer As New JavaScriptSerializer()
        Private ReadOnly tables As New Dictionary(Of String, DataTable)(StringComparer.OrdinalIgnoreCase)

        Public Sub Initialize(ByVal dataDirectory As String)
            LoadTable("TableAlias", dataDirectory, "TableName", GetType(String))
            LoadTable("DateFormat", dataDirectory, "FormatString", GetType(String))
            LoadTable("TimeFormat", dataDirectory, "FormatString", GetType(String))
            LoadGraphTable(dataDirectory)
            LoadGraphResultsTable(dataDirectory)
            tables("TableAlias").DefaultView.Sort = "TableName asc"
            tables("DateFormat").DefaultView.Sort = "FormatString asc"
            tables("TimeFormat").DefaultView.Sort = "FormatString asc"
            tables("GraphData").DefaultView.Sort = "ORDR_NBR asc"
        End Sub

        Public Function GetTable(ByVal tableName As String) As DataTable
            Dim table As DataTable = Nothing
            If tables.TryGetValue(tableName, table) Then Return table
            Throw New InvalidDataException("Unknown data table: " & tableName)
        End Function

        Public Sub Save(ByVal table As DataTable, ByVal dataDirectory As String)
            If table Is Nothing OrElse String.IsNullOrEmpty(table.TableName) Then Throw New ArgumentException("A named data table is required.", NameOf(table))
            Dim rows As New List(Of Dictionary(Of String, Object))()
            For Each dataRow As DataRow In table.Rows
                If dataRow.RowState = DataRowState.Deleted Then Continue For
                Dim row As New Dictionary(Of String, Object)(StringComparer.Ordinal)
                For Each column As DataColumn In table.Columns
                    row(column.ColumnName) = If(dataRow(column) Is DBNull.Value, Nothing, dataRow(column))
                Next
                rows.Add(row)
            Next

            Dim filePath = Path.Combine(dataDirectory, table.TableName & ".json")
            Dim temporaryPath = filePath & "." & Guid.NewGuid().ToString("N") & ".tmp"
            Try
                File.WriteAllText(temporaryPath, serializer.Serialize(rows))
                If File.Exists(filePath) Then
                    File.Replace(temporaryPath, filePath, Nothing)
                Else
                    File.Move(temporaryPath, filePath)
                End If
            Finally
                If File.Exists(temporaryPath) Then File.Delete(temporaryPath)
            End Try
        End Sub

        Public Sub AddGraphDataResult(ByVal number As String, ByVal color As String, ByVal dataDirectory As String)
            Dim table = tables("GraphDataResults")
            Dim nextId As Integer = 1
            For Each row As DataRow In table.Rows
                nextId = Math.Max(nextId, Convert.ToInt32(row("RESULT_ID")) + 1)
            Next
            table.Rows.Add(nextId, number, color)
            Save(table, dataDirectory)
        End Sub

        Private Sub LoadTable(ByVal tableName As String, ByVal dataDirectory As String, ByVal columnName As String, ByVal columnType As Type)
            Dim table As New DataTable(tableName)
            table.Columns.Add(columnName, columnType)
            LoadRows(table, dataDirectory)
            tables(tableName) = table
        End Sub

        Private Sub LoadGraphTable(ByVal dataDirectory As String)
            Dim table As New DataTable("GraphData")
            table.Columns.Add("ORDR_NBR", GetType(Integer))
            table.Columns.Add("NBR_VALUE", GetType(String))
            table.Columns.Add("VALUE", GetType(Double))
            table.Columns.Add("COLOR_ID", GetType(String))
            LoadRows(table, dataDirectory)
            tables("GraphData") = table
        End Sub

        Private Sub LoadGraphResultsTable(ByVal dataDirectory As String)
            Dim table As New DataTable("GraphDataResults")
            table.Columns.Add("RESULT_ID", GetType(Integer))
            table.Columns.Add("NBR_VALUE", GetType(String))
            table.Columns.Add("COLOR_ID", GetType(String))
            LoadRows(table, dataDirectory)
            tables("GraphDataResults") = table
        End Sub

        Private Sub LoadRows(ByVal table As DataTable, ByVal dataDirectory As String)
            Dim filePath = Path.Combine(dataDirectory, table.TableName & ".json")
            Dim json = File.ReadAllText(filePath)
            Dim rows = serializer.Deserialize(Of List(Of Dictionary(Of String, Object)))(json)
            If rows Is Nothing Then Throw New InvalidDataException("The JSON data must contain an array of rows: " & table.TableName)
            For Each source As Dictionary(Of String, Object) In rows
                Dim row = table.NewRow()
                For Each column As DataColumn In table.Columns
                    Dim value As Object = Nothing
                    If Not source.TryGetValue(column.ColumnName, value) Then
                        Throw New InvalidDataException("Missing column '" & column.ColumnName & "' in " & table.TableName)
                    End If
                    If value Is Nothing Then
                        row(column) = DBNull.Value
                    Else
                        row(column) = Convert.ChangeType(value, column.DataType)
                    End If
                Next
                table.Rows.Add(row)
            Next
        End Sub
    End Class
End Namespace
