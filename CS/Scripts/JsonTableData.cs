using System;
using System.Collections.Generic;
using System.Data;
using System.IO;
using System.Linq;
using System.Reflection;
using System.Text.Json;

namespace ScriptHelp.Scripts
{
    internal sealed class TableAliasRow
    {
        public TableAliasRow() { }
        public string TableName { get; set; }
    }

    internal sealed class FormatRow
    {
        public FormatRow() { }
        public string FormatString { get; set; }
    }

    internal sealed class GraphDataRow
    {
        public GraphDataRow() { }
        public int ORDR_NBR { get; set; }
        public string NBR_VALUE { get; set; }
        public double VALUE { get; set; }
        public string COLOR_ID { get; set; }
    }

    internal sealed class GraphDataResultRow
    {
        public GraphDataResultRow() { }
        public int RESULT_ID { get; set; }
        public string NBR_VALUE { get; set; }
        public string COLOR_ID { get; set; }
    }

    internal static class JsonTableData
    {
        public static void Load<T>(DataTable table, string tableName, string filePath) where T : new()
        {
            PropertyInfo[] properties = typeof(T).GetProperties();
            string json = File.ReadAllText(filePath);
            T[] rows = ReadRows<T>(json, filePath, properties);

            DataTable staged = new DataTable(tableName);
            foreach (PropertyInfo property in properties)
            {
                staged.Columns.Add(property.Name, property.PropertyType);
            }
            foreach (T item in rows)
            {
                DataRow row = staged.NewRow();
                foreach (PropertyInfo property in properties)
                {
                    row[property.Name] = property.GetValue(item) ?? DBNull.Value;
                }
                staged.Rows.Add(row);
            }

            table.Clear();
            table.DefaultView.Sort = string.Empty;
            table.Columns.Clear();
            table.TableName = tableName;
            foreach (DataColumn column in staged.Columns)
            {
                table.Columns.Add(column.ColumnName, column.DataType);
            }
            foreach (DataRow row in staged.Rows)
            {
                table.Rows.Add(row.ItemArray);
            }
        }

        public static string Serialize<T>(DataTable table) where T : new()
        {
            PropertyInfo[] properties = typeof(T).GetProperties();
            if (table.Columns.Count != properties.Length || properties.Any(property =>
                !table.Columns.Cast<DataColumn>().Any(column => column.ColumnName == property.Name && column.DataType == property.PropertyType)))
            {
                throw new InvalidDataException("The data table '" + table.TableName + "' does not match its JSON schema.");
            }

            List<T> rows = new List<T>();
            foreach (DataRow row in table.Rows)
            {
                if (row.RowState == DataRowState.Deleted)
                {
                    continue;
                }
                T item = new T();
                foreach (PropertyInfo property in properties)
                {
                    object value = row[property.Name];
                    if (value == DBNull.Value && property.PropertyType.IsValueType)
                    {
                        throw new InvalidDataException("Column '" + property.Name + "' cannot be null in table '" + table.TableName + "'.");
                    }
                    property.SetValue(item, value == DBNull.Value ? null : value);
                }
                rows.Add(item);
            }
            string json = JsonSerializer.Serialize(rows);
            ReadRows<T>(json, table.TableName, properties);
            return json;
        }

        private static T[] ReadRows<T>(string json, string source, PropertyInfo[] properties)
        {
            using (JsonDocument document = JsonDocument.Parse(json))
            {
                if (document.RootElement.ValueKind != JsonValueKind.Array)
                {
                    throw new InvalidDataException("The JSON data must contain an array of rows: " + source);
                }

                int index = 0;
                foreach (JsonElement row in document.RootElement.EnumerateArray())
                {
                    if (row.ValueKind != JsonValueKind.Object)
                    {
                        throw new InvalidDataException("Row " + index + " must be an object: " + source);
                    }
                    HashSet<string> seen = new HashSet<string>(StringComparer.Ordinal);
                    foreach (JsonProperty value in row.EnumerateObject())
                    {
                        PropertyInfo property = properties.FirstOrDefault(p => p.Name == value.Name);
                        if (property == null || !seen.Add(value.Name))
                        {
                            throw new InvalidDataException("Unexpected or duplicate column '" + value.Name + "' in row " + index + ": " + source);
                        }
                        int integer;
                        double number;
                        bool valid = property.PropertyType == typeof(string)
                            ? value.Value.ValueKind == JsonValueKind.String || value.Value.ValueKind == JsonValueKind.Null
                            : property.PropertyType == typeof(int)
                                ? value.Value.ValueKind == JsonValueKind.Number && value.Value.TryGetInt32(out integer)
                                : property.PropertyType == typeof(double) && value.Value.ValueKind == JsonValueKind.Number &&
                                  value.Value.TryGetDouble(out number) && !double.IsNaN(number) && !double.IsInfinity(number);
                        if (!valid)
                        {
                            throw new InvalidDataException("Invalid value for column '" + value.Name + "' in row " + index + ": " + source);
                        }
                    }
                    foreach (PropertyInfo property in properties)
                    {
                        if (!seen.Contains(property.Name))
                        {
                            throw new InvalidDataException("Missing column '" + property.Name + "' in row " + index + ": " + source);
                        }
                    }
                    index++;
                }
            }
            return JsonSerializer.Deserialize<T[]>(json);
        }
    }
}
