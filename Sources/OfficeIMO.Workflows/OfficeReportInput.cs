using System.Data;
using System.Globalization;
using System.Text.Json;
using OfficeIMO.Reporting;

namespace OfficeIMO.Workflows;

/// <summary>Turns a JSON file or caller-supplied rows into typed report tables and parameter values.</summary>
internal static class OfficeReportInput {
    private const int MaxFileBytes = 64 * 1024 * 1024;
    private const int MaxUntrustedFileBytes = 8 * 1024 * 1024;

    internal static ReportData Read(ReportDocument report, OfficeReportExportOptions options, CancellationToken token) {
        var data = options.UseUntrustedLimits
            ? new ReportData { MaxPages = 250, MaxRows = 25_000, MaxCells = 250_000, MaxWork = 1_000_000 }
            : new ReportData();
        // The export happens now, with rows supplied for it. Saved rows keep their own unknown age.
        data.PrintDate = DateTimeOffset.Now;
        data.TimeZone = TimeZoneInfo.Local;
        if (!options.Crystal.UseSavedData) data.RefreshedAt = data.PrintDate;
        var budget = new Budget(data.MaxRows, data.MaxCells);
        if (options.DataPath is { } path) {
            if (!string.Equals(Path.GetExtension(path), ".json", StringComparison.OrdinalIgnoreCase))
                throw new NotSupportedException("Expected a JSON data file.");
            using var source = (options.OpenDataFile ?? File.OpenRead)(path);
            int limit = options.UseUntrustedLimits ? MaxUntrustedFileBytes : MaxFileBytes;
            if (source.Length > limit) throw new InvalidDataException($"The report data file exceeds {limit / (1024 * 1024)} MiB.");
            using var json = JsonDocument.Parse(source, new JsonDocumentOptions { MaxDepth = 6 });
            ReadFile(report, json.RootElement, data, budget, token);
        } else if (options.Data is { } rows) {
            foreach (var entry in rows) {
                if (entry.Key.Length == 0 && report.DatasetNames.Count != 1)
                    throw new InvalidDataException("Name the dataset for each set of rows. This report has: " + string.Join(", ", report.DatasetNames) + ".");
                string name = rows.Count == 1 && report.DatasetNames.Count == 1 ? report.DatasetNames[0] : entry.Key;
                AddRows(report, name, entry.Value, data, budget, token);
            }
        }
        if (options.Parameters != null) {
            foreach (var parameter in options.Parameters) SetParameter(report, parameter.Key, parameter.Value, FromObject, data);
        }
        return data;
    }

    private static void ReadFile(ReportDocument report, JsonElement root, ReportData data, Budget budget, CancellationToken token) {
        if (root.ValueKind == JsonValueKind.Array) {
            if (report.DatasetNames.Count != 1)
                throw new InvalidDataException("This report does not have exactly one dataset. Name each dataset in a datasets object.");
            AddTable(report, report.DatasetNames[0], Rows(root), data, budget, token);
            return;
        }
        foreach (var section in Members(root)) {
            if (section.Key == "datasets") {
                foreach (var dataset in Members(section.Value))
                    AddTable(report, dataset.Key, Rows(dataset.Value), data, budget, token);
            } else if (section.Key == "parameters") {
                foreach (var parameter in Members(section.Value)) {
                    if (parameter.Value.ValueKind == JsonValueKind.Array) {
                        SetParameter(report, parameter.Key, parameter.Value.EnumerateArray().ToArray(), (item, type) =>
                            FromJson((JsonElement)item!, type), data);
                    } else {
                        SetParameter(report, parameter.Key, parameter.Value, (item, type) => FromJson((JsonElement)item!, type), data);
                    }
                }
            } else {
                throw new InvalidDataException("Expected datasets or parameters.");
            }
        }
    }

    /// <summary>Adds caller rows, which may carry more fields than the report reads.</summary>
    private static void AddRows(ReportDocument report, string name, IEnumerable<IReadOnlyDictionary<string, object?>> rows,
        ReportData data, Budget budget, CancellationToken token) {
        var table = report.CreateDataTable(name);
        foreach (var row in rows) {
            token.ThrowIfCancellationRequested();
            budget.Take(table.Columns.Count);
            var values = new object[table.Columns.Count];
            foreach (DataColumn column in table.Columns) {
                if (!row.TryGetValue(column.ColumnName, out object? value))
                    throw new InvalidDataException("Missing report field: " + column.ColumnName + ".");
                values[column.Ordinal] = FromObject(value, column.DataType) ?? DBNull.Value;
            }
            table.Rows.Add(values);
        }
        data.Tables.Add(name, table);
    }

    /// <summary>Adds rows from a data file, where an unknown field is more likely a mistake than extra detail.</summary>
    private static void AddTable(ReportDocument report, string name, IEnumerable<IEnumerable<KeyValuePair<string, JsonElement>>> rows,
        ReportData data, Budget budget, CancellationToken token) {
        var table = report.CreateDataTable(name);
        var columns = table.Columns.Cast<DataColumn>().ToDictionary(column => column.ColumnName, StringComparer.Ordinal);
        foreach (var row in rows) {
            token.ThrowIfCancellationRequested();
            budget.Take(columns.Count);
            var values = new object[columns.Count];
            int count = 0;
            foreach (var field in row) {
                if (!columns.TryGetValue(field.Key, out var column)) throw new InvalidDataException("Unknown report field: " + field.Key + ".");
                values[column.Ordinal] = FromJson(field.Value, column.DataType) ?? DBNull.Value;
                count++;
            }
            if (count != columns.Count) {
                int missing = Array.IndexOf(values, null);
                throw new InvalidDataException("Missing report field: " + table.Columns[missing].ColumnName + ".");
            }
            table.Rows.Add(values);
        }
        data.Tables.Add(name, table);
    }

    private static void SetParameter(ReportDocument report, string name, object? value, Func<object?, Type, object?> convert, ReportData data) {
        var parameter = report.Parameters.FirstOrDefault(item => item.Name == name);
        // The report rejects unknown names with its own error code.
        if (parameter == null) data.Parameters.Set(name, value);
        else if (value is System.Collections.IEnumerable items and not string)
            data.Parameters.Set(name, items.Cast<object?>().Select(item => convert(item, parameter.ValueType)).ToArray());
        else data.Parameters.Set(name, convert(value, parameter.ValueType));
    }

    private static IEnumerable<IEnumerable<KeyValuePair<string, JsonElement>>> Rows(JsonElement element) =>
        element.ValueKind == JsonValueKind.Array ? element.EnumerateArray().Select(Members) : throw new InvalidDataException("Expected a row array.");

    private static IEnumerable<KeyValuePair<string, JsonElement>> Members(JsonElement element) {
        if (element.ValueKind != JsonValueKind.Object) throw new InvalidDataException("Expected a JSON object.");
        var names = new HashSet<string>(StringComparer.Ordinal);
        foreach (var member in element.EnumerateObject()) {
            if (!names.Add(member.Name)) throw new InvalidDataException("Duplicate name in the report data: " + member.Name + ".");
            yield return new(member.Name, member.Value);
        }
    }

    private static object? FromJson(JsonElement field, Type type) => field.ValueKind switch {
        JsonValueKind.Null => null,
        JsonValueKind.True or JsonValueKind.False when type == typeof(bool) || type == typeof(object) => field.GetBoolean(),
        JsonValueKind.Number when type == typeof(short) => field.GetInt16(),
        JsonValueKind.Number when type == typeof(int) => field.GetInt32(),
        JsonValueKind.Number when type == typeof(double) => field.GetDouble(),
        JsonValueKind.Number when type == typeof(decimal) || type == typeof(object) => ExactDecimal(field),
        // Every input keeps the written clock time, so the result does not depend on this computer's time zone.
        JsonValueKind.String when type == typeof(DateTime) => field.TryGetDateTimeOffset(out var moment) ? moment.DateTime : field.GetDateTime(),
        JsonValueKind.String when type == typeof(string) || type == typeof(object) => field.GetString(),
        _ => throw new InvalidDataException("Expected a scalar value matching the report field or parameter type.")
    };

    private static object? FromObject(object? value, Type type) {
        if (value is null or DBNull || type.IsInstanceOfType(value)) return value;
        try {
            if (value is DateTimeOffset moment && type == typeof(DateTime)) return moment.DateTime;
            if (value is string written) {
                // Thousands separators stay out: "1,5" would otherwise become 15.
                if (type == typeof(DateTime)) return DateTimeOffset.Parse(written, CultureInfo.InvariantCulture, DateTimeStyles.AssumeUniversal).DateTime;
                if (type == typeof(decimal)) return decimal.Parse(written, NumberStyles.Float, CultureInfo.InvariantCulture);
                if (type == typeof(double)) return double.Parse(written, NumberStyles.Float, CultureInfo.InvariantCulture);
            }
            if (type == typeof(string) && value is IFormattable text) return text.ToString(null, CultureInfo.InvariantCulture);
            if (value is IConvertible) {
                object converted = Convert.ChangeType(value, type, CultureInfo.InvariantCulture);
                // Rounding a fraction to fit an integer column would change the report without a warning.
                if (value is double or float or decimal && (type == typeof(int) || type == typeof(short)) &&
                    Convert.ToDecimal(value, CultureInfo.InvariantCulture) != Convert.ToDecimal(converted, CultureInfo.InvariantCulture))
                    throw new InvalidDataException("A fractional number does not fit a whole-number report field.");
                return converted;
            }
        } catch (Exception error) when (error is FormatException or InvalidCastException or OverflowException) {
            throw new InvalidDataException($"A {value.GetType().Name} value cannot be used as {type.Name} in this report.", error);
        }
        throw new InvalidDataException($"A {value.GetType().Name} value cannot be used as {type.Name} in this report.");
    }

    private static decimal ExactDecimal(JsonElement field) {
        // Decimal parsing can round a tiny amount to zero or discard fractional cents.
        // Accept plain JSON decimals only when the parsed value round-trips exactly.
        string raw = field.GetRawText();
        if (raw.Length > 64 || raw.IndexOfAny(new[] { 'e', 'E' }) >= 0 || !field.TryGetDecimal(out decimal value))
            throw new InvalidDataException("Expected a plain decimal without an exponent.");
        if (raw.IndexOf('.') >= 0) raw = raw.TrimEnd('0').TrimEnd('.');
        if (raw == "-0") raw = "0";
        if (value.ToString("0.############################", CultureInfo.InvariantCulture) != raw)
            throw new InvalidDataException("Report number exceeds decimal precision.");
        return value;
    }

    private sealed class Budget(int rows, int cells) {
        private int _rows = rows;
        private long _cells = cells;

        internal void Take(int columns) {
            if (--_rows < 0 || (_cells -= columns) < 0) throw new InvalidDataException("The report data exceeds the row or cell limit.");
        }
    }
}
