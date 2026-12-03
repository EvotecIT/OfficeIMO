using System.Data;

namespace OfficeIMO.Reporting.Model;

internal sealed record ReportDataset(string Name, IReadOnlyDictionary<string, string> Fields,
    IReadOnlyDictionary<string, Type>? FieldTypes = null, ReportRecordExecution? Execution = null) {
    internal DataTable Snapshot(DataTable source, CancellationToken cancellationToken) {
        var table = new DataTable(Name);
        var columns = new DataColumn[Fields.Count];
        int position = 0;
        foreach (var field in Fields) {
            DataColumn? column = source.Columns.Cast<DataColumn>()
                .FirstOrDefault(candidate => StringComparer.Ordinal.Equals(candidate.ColumnName, field.Value));
            if (column is null) {
                throw new ReportException("REPORT_BINDING_COLUMN", Name,
                    $"Dataset '{Name}' requires the supplied column '{field.Value}' for field '{field.Key}'.");
            }
            if (FieldTypes is not null && FieldTypes.TryGetValue(field.Key, out Type? expectedType) && column.DataType != expectedType) {
                throw new ReportException("REPORT_BINDING_TYPE", Name,
                    $"Dataset '{Name}' requires '{field.Value}' as {expectedType.Name}, but the supplied column is {column.DataType.Name}.");
            }

            table.Columns.Add(field.Key, column.DataType);
            columns[position++] = column;
        }

        foreach (DataRow sourceRow in source.Rows) {
            cancellationToken.ThrowIfCancellationRequested();
            if (sourceRow.RowState == DataRowState.Deleted) {
                continue;
            }

            var values = new object[columns.Length];
            for (int i = 0; i < columns.Length; i++) {
                object value = sourceRow[columns[i]];
                if (!IsSupported(value)) {
                    throw new ReportException("REPORT_BINDING_TYPE", Name,
                        $"Dataset '{Name}' contains an unsupported value in column '{columns[i].ColumnName}'.");
                }

                values[i] = value;
            }

            table.Rows.Add(values);
        }

        return table;
    }

    private static bool IsSupported(object value) =>
        value is DBNull or string or bool or DateTime or decimal or double or float
            or byte or sbyte or short or ushort or int or uint or long or ulong;
}
