namespace OfficeIMO.Data.Parquet;

internal static class ParquetSelection {
    /// <summary>Resolves the selected top-level columns and row groups, in output order.</summary>
    internal static (SchemaNode[] Columns, int[] Groups) Resolve(Footer footer, ParquetReaderOptions options) {
        var byName = footer.Roots.ToDictionary(column => column.Field.Name, StringComparer.Ordinal);
        var columns = options.Columns is null ? footer.Roots : options.Columns.Select(name => byName.TryGetValue(name, out var column)
            ? column : throw new ArgumentException($"Unknown Parquet column '{name}'.", nameof(options))).ToArray();
        var groups = options.RowGroups?.ToArray() ?? Enumerable.Range(0, footer.Groups.Length).ToArray();
        if (groups.Any(index => index < 0 || index >= footer.Groups.Length))
            throw new ArgumentOutOfRangeException(nameof(options), "A row-group index is outside the file.");
        if (groups.Distinct().Count() != groups.Length || columns.Distinct().Count() != columns.Length)
            throw new ArgumentException("Selections cannot contain duplicate entries.", nameof(options));
        return (columns, groups);
    }
}
