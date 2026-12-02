namespace OfficeIMO.IWork.Internal;

internal static partial class IWorkNumbersChartReader {
    private const int MaximumCategoryCount = 256;

    private static bool TryReadChartData(IWorkSourceDocument source, IWorkTable table,
        IWorkWireMessage formulas, IWorkWireMessage grid, IWorkProjectionBudget budget,
        out (int HeaderRow, int LastDataRow, int CategoryColumn, int LastSeriesColumn) selection) {
        selection = default;
        int categoryCount = formulas.FieldCount(3);
        int seriesCount = formulas.FieldCount(1);
        if (seriesCount is < 1 or > 2 || categoryCount is < 1 or > MaximumCategoryCount
            || formulas.FieldCount(4) != seriesCount || grid.FieldCount(1) != seriesCount
            || grid.FieldCount(2) != categoryCount || grid.FieldCount(3) != seriesCount
            || table.FormulaIdentifier is not Guid identifier || !table.CellStorageIsComplete
            || table.ColumnCount >= 16_384 || table.HiddenRows.Count != 0 || table.HiddenColumns.Count != 0 || table.MergedRanges.Count != 0) return false;

        var values = ReadChartReferences(formulas, 1, source, identifier, budget);
        var categories = ReadChartReferences(formulas, 3, source, identifier, budget);
        var seriesNames = ReadChartReferences(formulas, 4, source, identifier, budget);
        if (values == null || categories == null || seriesNames == null) return false;
        int firstDataRow = values[0].FirstRow;
        int finalDataRow = values[0].LastRow;
        int categoryColumn = categories[0].Column;
        int finalSeriesColumn = categoryColumn + seriesCount;
        if (firstDataRow <= 1 || finalDataRow > table.RowCount || finalSeriesColumn > table.ColumnCount
            || finalDataRow - firstDataRow + 1 != categoryCount) return false;

        // The column order and labels come from the mediator, while the cache corroborates the
        // selected table, ordering and complete typed content. Stale or virtual chart data is outside this profile.
        if (!ReadLabels(grid, 1, seriesCount, budget, out string[] seriesLabels)
            || !ReadLabels(grid, 2, categoryCount, budget, out string[] categoryLabels)) return false;
        var rows = IWorkObjectIndex.TryGetMessages(grid, 3, out bool malformedRows);
        if (malformedRows || rows.Count != seriesCount) return false;

        for (int index = 0; index < categoryCount; index++) {
            source.CancellationToken.ThrowIfCancellationRequested();
            int row = firstDataRow + index;
            if (categories[index] != (row, row, categoryColumn)
                || !MatchesChartLabel(table.GetCell(row, categoryColumn), categoryLabels[index])) return false;
        }
        for (int index = 0; index < seriesCount; index++) {
            int column = categoryColumn + index + 1;
            int header = firstDataRow - 1;
            if (seriesNames[index] != (header, header, column) || values[index] != (firstDataRow, finalDataRow, column)
                || !MatchesChartLabel(table.GetCell(header, column), seriesLabels[index])
                || rows[index].TotalFieldCount != categoryCount || rows[index].FieldCount(1) != categoryCount) return false;
            var cachedValues = IWorkObjectIndex.TryGetMessages(rows[index], 1, out bool malformedValues);
            if (malformedValues || cachedValues.Count != categoryCount) return false;
            for (int valueIndex = 0; valueIndex < categoryCount; valueIndex++) {
                source.CancellationToken.ThrowIfCancellationRequested();
                IWorkTableCell? cell = table.GetCell(firstDataRow + valueIndex, column);
                IWorkWireMessage cached = cachedValues[valueIndex];
                if (cached.TotalFieldCount != 1 || cell is not { Kind: IWorkCellKind.Number, Value: double value }
                    || cached.GetDouble(1) != value) return false;
            }
        }
        selection = (firstDataRow - 1, finalDataRow, categoryColumn, finalSeriesColumn);
        return true;
    }

    private static (int FirstRow, int LastRow, int Column)[]? ReadChartReferences(IWorkWireMessage storage, int field,
        IWorkSourceDocument source, Guid identifier, IWorkProjectionBudget budget) {
        var messages = IWorkObjectIndex.TryGetMessages(storage, field, out bool malformed);
        if (malformed || messages.Count != storage.FieldCount(field)) return null;
        var result = new (int, int, int)[messages.Count];
        for (int index = 0; index < messages.Count; index++) {
            source.CancellationToken.ThrowIfCancellationRequested();
            budget.AddFormulaRenderingOperations(4);
            if (!IWorkFormulaReader.TryReadNumbersChartReference(messages[index], source.Options.MaxFormulaNodes,
                    identifier, out result[index])) return null;
        }
        return result;
    }

    private static bool ReadLabels(IWorkWireMessage grid, int field, int count, IWorkProjectionBudget budget,
        out string[] labels) {
        labels = new string[count];
        if (grid.HasUnexpectedWireKind(field, IWorkWireKind.Bytes)) return false;
        int index = 0;
        foreach (byte[] bytes in grid.EnumerateRepeatedBytes(field)) {
            if (!IWorkTextReader.TryDecodeUtf8(bytes, budget, out string value)
                || string.IsNullOrWhiteSpace(value) || value.Length > 255 || value.Any(char.IsControl)) return false;
            labels[index++] = value;
        }
        return index == count;
    }

    private static bool MatchesChartLabel(IWorkTableCell? cell, string label) =>
        cell is { Kind: IWorkCellKind.Text, Value: string text } && string.Equals(text, label, StringComparison.Ordinal);
}
