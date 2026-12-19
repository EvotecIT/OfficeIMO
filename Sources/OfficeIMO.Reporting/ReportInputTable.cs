using System.Data;
using System.Diagnostics.CodeAnalysis;
using System.Globalization;
using System.Reflection;
using OfficeIMO.Data;

namespace OfficeIMO.Reporting;

internal static class ReportInputTable {
    internal static DataTable Create(string name, IEnumerable<KeyValuePair<string, Type>> columns) {
        var table = new DataTable(name) { Locale = CultureInfo.InvariantCulture };
        var seen = new HashSet<string>(StringComparer.Ordinal);
        foreach (var column in columns) {
            if (!seen.Add(column.Key)) continue;
            // Keep the accepted types explicit so trimming preserves the required DataColumn members.
            var type = column.Value;
            table.Columns.Add(column.Key, type == typeof(short) ? typeof(short)
                : type == typeof(int) ? typeof(int)
                : type == typeof(double) ? typeof(double)
                : type == typeof(decimal) ? typeof(decimal)
                : type == typeof(DateTime) ? typeof(DateTime)
                : type == typeof(string) ? typeof(string)
                : type == typeof(bool) ? typeof(bool)
                : type == typeof(object) ? typeof(object)
                : throw new ReportException("REPORT_FIELD_TYPE", column.Key, "Unsupported input field type."));
        }
        return table;
    }

    internal static DataTable Populate<[DynamicallyAccessedMembers(DynamicallyAccessedMemberTypes.PublicProperties)] T>(
        DataTable table, IEnumerable<T> rows, IReadOnlyDictionary<string, string>? columnMap,
        int maxRows, int maxCells, CancellationToken token) {
        try {
            ArgumentNullException.ThrowIfNull(rows);
            ArgumentOutOfRangeException.ThrowIfLessThan(maxRows, 1);
            ArgumentOutOfRangeException.ThrowIfLessThan(maxCells, 1);
            token.ThrowIfCancellationRequested();
            string[] names = table.Columns.Cast<DataColumn>().Select(c => c.ColumnName).ToArray();
            if (columnMap != null) {
                var indices = Enumerable.Range(0, names.Length).ToDictionary(i => names[i], StringComparer.Ordinal);
                foreach (var entry in columnMap) {
                    if (!indices.TryGetValue(entry.Key, out int index) || string.IsNullOrWhiteSpace(entry.Value))
                        throw Missing(table, entry.Key);
                    names[index] = entry.Value;
                    indices.Remove(entry.Key);
                }
                if (indices.Count > 0) throw Missing(table, indices.Keys.First());
            }

            PropertyInfo[]? properties = null;
            PropertyInfo[] BindProperties() {
                var mapped = new PropertyInfo[names.Length];
                var readable = PublicInstanceProperties.Get(typeof(T)).Where(p => p.GetMethod?.IsPublic == true)
                    .ToDictionary(p => p.Name, StringComparer.Ordinal);
                for (int i = 0; i < names.Length; i++) {
                    if (!readable.TryGetValue(names[i], out var property)) throw Missing(table, names[i]);
                    mapped[i] = property;
                }
                return mapped;
            }

            foreach (T row in rows) {
                token.ThrowIfCancellationRequested();
                if (table.Rows.Count >= maxRows)
                    throw ReportLimit.Exceeded("REPORT_ROW_LIMIT", nameof(maxRows), maxRows, table.TableName, "Input exceeds the row limit.");
                if (((long)table.Rows.Count + 1) * names.Length > maxCells)
                    throw ReportLimit.Exceeded("REPORT_CELL_LIMIT", nameof(maxCells), maxCells, table.TableName, "Input exceeds the cell limit.");
                if (row is null) throw new ReportException("REPORT_BINDING_TYPE", table.TableName, "An input record is null.");
                var values = new object[names.Length];
                for (int i = 0; i < names.Length; i++) {
                    object? value;
                    if (row is IReadOnlyDictionary<string, object?> readOnly) {
                        if (!readOnly.TryGetValue(names[i], out value)) throw Missing(table, names[i]);
                    } else if (row is IDictionary<string, object?> dictionary) {
                        if (!dictionary.TryGetValue(names[i], out value)) throw Missing(table, names[i]);
                    } else if (row is System.Collections.IDictionary entries) {
                        if (!entries.Contains(names[i])) throw Missing(table, names[i]);
                        value = entries[names[i]];
                    } else {
                        properties ??= BindProperties();
                        value = properties[i].GetValue(row);
                    }
                    if (value is not (null or DBNull) && !table.Columns[i].DataType.IsInstanceOfType(value))
                        throw new ReportException("REPORT_BINDING_TYPE", table.TableName, $"Incorrect type for '{names[i]}'.");
                    values[i] = value ?? DBNull.Value;
                }
                table.Rows.Add(values);
            }
            return table;
        } catch {
            table.Dispose();
            throw;
        }
    }

    private static ReportException Missing(DataTable table, string name) =>
        new("REPORT_BINDING_COLUMN", table.TableName, $"Missing or invalid input column '{name}'.");
}
