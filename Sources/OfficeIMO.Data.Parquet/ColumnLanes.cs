namespace OfficeIMO.Data.Parquet;

/// <summary>How a selected column is read: through nested reconstruction or straight from its typed values.</summary>
internal enum ColumnLane {
    Nested,
    /// <summary>A flat value converted to its logical type when the row is read, as nested values are.</summary>
    Converted,
    Text,
    Boolean,
    Int32,
    Int64,
    Single,
    Double
}

internal static class ColumnLanes {
    /// <summary>
    /// An unrepeated top-level leaf whose logical type is its physical type reads its value as stored. These are the
    /// types <see cref="Values.FromPhysical"/> returns unchanged, plus UTF-8 text.
    /// </summary>
    internal static ColumnLane For(SchemaNode column, bool temporalAsInteger) {
        if (column.Children.Length != 0 || column.Field.IsRepeated) return ColumnLane.Nested;
        return column.Field.Type switch {
            ParquetType.Boolean when column.Field.Physical == 0 => ColumnLane.Boolean,
            ParquetType.Int32 when column.Field.Physical == 1 => ColumnLane.Int32,
            ParquetType.Int64 when column.Field.Physical == 2 => ColumnLane.Int64,
            ParquetType.Single when column.Field.Physical == 4 => ColumnLane.Single,
            ParquetType.Double when column.Field.Physical == 5 => ColumnLane.Double,
            ParquetType.String when column.Field.Physical == 6 => ColumnLane.Text,
            _ => ColumnLane.Converted
        };
    }

    /// <summary>
    /// Converts a stored value; a byte array is copied, so its size is charged to <paramref name="budget"/> and, when
    /// given, to the reader's cumulative <paramref name="expanded"/> budget.
    /// </summary>
    internal static object Convert(SchemaNode node, object value, bool temporalAsInteger, DecodeBudget budget, DecodeBudget? expanded = null) {
        try {
            if (value is byte[] bytes) {
                budget.Charge(2L * bytes.Length);
                expanded?.Charge(2L * bytes.Length);
            }
            return Values.FromPhysical(node.Field, value, temporalAsInteger);
        } catch (Exception ex) when (ex is OverflowException or ArgumentOutOfRangeException) {
            throw new InvalidDataException($"Parquet value in {string.Join(".", node.Path)} exceeds the range of {node.Field.Type}.", ex);
        }
    }
}
