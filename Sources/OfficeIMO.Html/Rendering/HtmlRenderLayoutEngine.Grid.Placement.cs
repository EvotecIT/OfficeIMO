using System.Globalization;

namespace OfficeIMO.Html;

internal sealed partial class HtmlRenderLayoutEngine {
    private List<GridItem> PlaceGridItems(
        IReadOnlyList<FlexItem> items,
        int explicitColumnCount,
        int explicitRowCount,
        HtmlRenderBoxStyle containerStyle,
        string source,
        IReadOnlyDictionary<string, int> columnLineNames,
        IReadOnlyDictionary<string, int> rowLineNames,
        out int columnCount,
        out int rowCount,
        out int leadingColumnCount,
        out int leadingRowCount,
        bool allowImplicitColumns = true,
        bool allowImplicitRows = true) {
        var gridItems = items
            .OrderBy(item => item.Style.Order)
            .ThenBy(item => item.SourceIndex)
            .Select(item => CreateGridItem(item, columnLineNames, rowLineNames, explicitColumnCount, explicitRowCount))
            .ToList();
        leadingColumnCount = 0;
        leadingRowCount = 0;
        foreach (GridItem item in gridItems) {
            if (!allowImplicitColumns) {
                GridAxisPlacement column = ClampGridAxisPlacement(item.RequestedColumn, item.ColumnSpan, explicitColumnCount);
                item.RequestedColumn = column.Start;
                item.ColumnSpan = column.Span;
            }
            if (!allowImplicitRows) {
                GridAxisPlacement row = ClampGridAxisPlacement(item.RequestedRow, item.RowSpan, explicitRowCount);
                item.RequestedRow = row.Start;
                item.RowSpan = row.Span;
            }
            if (allowImplicitColumns) leadingColumnCount = Math.Max(leadingColumnCount, -Math.Min(0, item.RequestedColumn ?? 0));
            if (allowImplicitRows) leadingRowCount = Math.Max(leadingRowCount, -Math.Min(0, item.RequestedRow ?? 0));
        }
        EnsureGridPlacementLimit((long)explicitColumnCount + leadingColumnCount);
        EnsureGridPlacementLimit((long)explicitRowCount + leadingRowCount);
        foreach (GridItem item in gridItems) {
            item.RequestedColumn = OffsetGridPosition(item.RequestedColumn, leadingColumnCount);
            item.RequestedRow = OffsetGridPosition(item.RequestedRow, leadingRowCount);
        }
        columnCount = Math.Max(1, explicitColumnCount + leadingColumnCount);
        int authoredRowCount = Math.Max(1, explicitRowCount + leadingRowCount);
        foreach (GridItem item in gridItems) {
            if (item.RequestedRow.HasValue) authoredRowCount = Math.Max(authoredRowCount, GridPlacementEnd(item.RequestedRow.Value, item.RowSpan));
            if (item.RequestedColumn.HasValue) columnCount = Math.Max(columnCount, GridPlacementEnd(item.RequestedColumn.Value, item.ColumnSpan));
            else columnCount = Math.Max(columnCount, item.ColumnSpan);
        }
        EnsureGridPlacementLimit(columnCount);

        IReadOnlyList<string> autoFlowTokens = HtmlRenderCssValues.SplitWhitespace(containerStyle.GridAutoFlow);
        bool dense = autoFlowTokens.Contains("dense");
        bool columnFlow = autoFlowTokens.Contains("column");
        if (autoFlowTokens.Any(token => token != "row" && token != "column" && token != "dense") || autoFlowTokens.Contains("row") && columnFlow) {
            ReportUnsupportedGridValue(source, "grid-auto-flow=" + containerStyle.GridAutoFlow);
            columnFlow = false;
        }

        var occupied = new HashSet<long>();
        var searches = new Dictionary<(int Column, int RowSpan, int ColumnSpan), (int Row, int Column)>();
        var contentRows = new HashSet<int>();
        var placed = new HashSet<GridItem>();
        int cursorRow = 0;
        int cursorColumn = 0;
        rowCount = Math.Max(1, explicitRowCount + leadingRowCount);

        foreach (GridItem item in gridItems.Where(item => item.RequestedRow.HasValue && item.RequestedColumn.HasValue)) {
            item.Row = item.RequestedRow!.Value;
            item.Column = item.RequestedColumn!.Value;
            CommitGridPlacement(item, occupied, placed, ref columnCount, ref rowCount);
        }

        foreach (GridItem item in gridItems.Where(item => !placed.Contains(item))) {
            if (!columnFlow && item.RequestedRow.HasValue && !item.RequestedColumn.HasValue) {
                item.Row = item.RequestedRow.Value;
                item.Column = FindGridColumn(occupied, item.Row, item.RowSpan, item.ColumnSpan, columnCount);
            } else if (columnFlow && item.RequestedColumn.HasValue && !item.RequestedRow.HasValue) {
                item.Column = item.RequestedColumn.Value;
                item.Row = FindGridRow(occupied, searches, item.Column, item.RowSpan, item.ColumnSpan);
            } else {
                continue;
            }
            CommitGridPlacement(item, occupied, placed, ref columnCount, ref rowCount);
            EnsureGridRowLimit(item, authoredRowCount, rowCount, contentRows, gridItems.Count - placed.Count);
        }

        foreach (GridItem item in gridItems) {
            if (placed.Contains(item)) continue;
            if (!columnFlow && item.RequestedColumn.HasValue) {
                int requestedColumn = item.RequestedColumn.Value;
                if (requestedColumn < cursorColumn) cursorRow++;
                cursorColumn = requestedColumn;
                while (!CanPlaceGridArea(occupied, cursorRow, requestedColumn, item.RowSpan, item.ColumnSpan)) cursorRow++;
                item.Row = cursorRow;
                item.Column = requestedColumn;
                cursorColumn = GridPlacementEnd(requestedColumn, item.ColumnSpan);
                if (cursorColumn >= columnCount) {
                    cursorRow++;
                    cursorColumn = 0;
                }
            } else if (columnFlow && item.RequestedRow.HasValue) {
                int requestedRow = item.RequestedRow.Value;
                if (requestedRow < cursorRow) cursorColumn++;
                cursorRow = requestedRow;
                while (!CanPlaceGridArea(occupied, requestedRow, cursorColumn, item.RowSpan, item.ColumnSpan)) cursorColumn++;
                item.Row = requestedRow;
                item.Column = cursorColumn;
                cursorRow = GridPlacementEnd(requestedRow, item.RowSpan);
                int columnFlowRowCount = Math.Max(explicitRowCount, item.RowSpan);
                if (cursorRow >= columnFlowRowCount) {
                    cursorColumn++;
                    cursorRow = 0;
                }
            } else {
                // Cells never become free again, so a dense search for the same area goes on where the last one ended.
                var area = (Column: -1, item.RowSpan, item.ColumnSpan);
                (int Row, int Column) denseStart = default;
                if (dense) searches.TryGetValue(area, out denseStart);
                int searchRow = dense ? denseStart.Row : cursorRow;
                int searchColumn = dense ? denseStart.Column : cursorColumn;
                int columnFlowRowCount = Math.Max(explicitRowCount + leadingRowCount, item.RowSpan);
                EnsureGridPlacementLimit(columnFlowRowCount);
                if (columnFlow) FindAutomaticGridPositionColumn(occupied, item.RowSpan, item.ColumnSpan, columnFlowRowCount, ref searchRow, ref searchColumn);
                else FindAutomaticGridPosition(occupied, item.RowSpan, item.ColumnSpan, columnCount, ref searchRow, ref searchColumn);
                if (dense) searches[area] = (searchRow, searchColumn);
                item.Row = searchRow;
                item.Column = searchColumn;
                if (columnFlow) {
                    cursorRow = searchRow + item.RowSpan;
                    cursorColumn = searchColumn;
                    if (cursorRow >= columnFlowRowCount) {
                        cursorColumn++;
                        cursorRow = 0;
                    }
                } else {
                    cursorRow = searchRow;
                    cursorColumn = GridPlacementEnd(searchColumn, item.ColumnSpan);
                    if (cursorColumn >= columnCount) {
                        cursorRow++;
                        cursorColumn = 0;
                    }
                }
            }
            CommitGridPlacement(item, occupied, placed, ref columnCount, ref rowCount);
            EnsureGridRowLimit(item, authoredRowCount, rowCount, contentRows, gridItems.Count - placed.Count);
        }

        rowCount = Math.Max(1, rowCount);
        return gridItems;
    }

    private void CommitGridPlacement(
        GridItem item,
        HashSet<long> occupied,
        ISet<GridItem> placed,
        ref int columnCount,
        ref int rowCount) {
        int itemRowEnd = item.Row + item.RowSpan;
        int itemColumnEnd = GridPlacementEnd(item.Column, item.ColumnSpan);
        MarkGridArea(occupied, item.Row, item.Column, item.RowSpan, item.ColumnSpan);
        rowCount = Math.Max(rowCount, itemRowEnd);
        columnCount = Math.Max(columnCount, itemColumnEnd);
        placed.Add(item);
    }

    /// <summary>
    /// Rows in which automatic placement starts an item grow with the content, and the operation limit bounds them.
    /// The rows that templates, line numbers and spans create stay limited, whether or not they hold anything.
    /// </summary>
    private void EnsureGridRowLimit(GridItem item, int authoredRowCount, int rowCount, HashSet<int> contentRows, int unplacedItems) {
        if (item.Row >= authoredRowCount) contentRows.Add(item.Row);
        // Each item that is still to be placed can start in one of the empty rows.
        EnsureGridPlacementLimit((long)rowCount - contentRows.Count - unplacedItems);
    }

    private GridItem CreateGridItem(
        FlexItem item,
        IReadOnlyDictionary<string, int> columnLineNames,
        IReadOnlyDictionary<string, int> rowLineNames,
        int explicitColumnCount,
        int explicitRowCount) {
        GridAxisPlacement column = ParseGridAxisPlacement(item.Style.GridColumnStart, item.Style.GridColumnEnd, item.Source, "grid-column", columnLineNames, explicitColumnCount);
        GridAxisPlacement row = ParseGridAxisPlacement(item.Style.GridRowStart, item.Style.GridRowEnd, item.Source, "grid-row", rowLineNames, explicitRowCount);
        return new GridItem(item, row.Start, column.Start, row.Span, column.Span);
    }

    private GridAxisPlacement ParseGridAxisPlacement(
        string startValue,
        string endValue,
        string source,
        string property,
        IReadOnlyDictionary<string, int> lineNames,
        int explicitTrackCount,
        int explicitStart = 0) {
        GridLine start = ParseGridLine(startValue, source, property + "-start", lineNames, explicitTrackCount, explicitStart);
        GridLine end = ParseGridLine(endValue, source, property + "-end", lineNames, explicitTrackCount, explicitStart);
        int span = start.Kind == GridLineKind.Span ? start.Value : end.Kind == GridLineKind.Span ? end.Value : 1;
        int? position = null;
        if (start.Kind == GridLineKind.Line) {
            position = start.Value;
            if (end.Kind == GridLineKind.Line && end.Value != start.Value) {
                position = Math.Min(start.Value, end.Value);
                long resolvedSpan = Math.Abs((long)end.Value - start.Value);
                EnsureGridPlacementLimit(resolvedSpan);
                span = (int)resolvedSpan;
            }
        } else if (end.Kind == GridLineKind.Line) {
            long resolvedStart = (long)end.Value - span;
            EnsureGridPlacementLimit(Math.Abs(resolvedStart));
            position = (int)resolvedStart;
        }

        return new GridAxisPlacement(position, Math.Max(1, span));
    }

    private GridLine ParseGridLine(string value, string source, string property, IReadOnlyDictionary<string, int> lineNames, int explicitTrackCount, int explicitStart) {
        string normalized = string.IsNullOrWhiteSpace(value) ? "auto" : value.Trim().ToLowerInvariant();
        if (normalized == "auto") return GridLine.Auto;
        if (normalized.StartsWith("span ", StringComparison.Ordinal)
            && int.TryParse(normalized.Substring(5).Trim(), NumberStyles.Integer, CultureInfo.InvariantCulture, out int span)
            && span > 0) {
            EnsureGridPlacementLimit(span);
            return new GridLine(GridLineKind.Span, span);
        }
        if (int.TryParse(normalized, NumberStyles.Integer, CultureInfo.InvariantCulture, out int line) && line != 0) {
            EnsureGridPlacementLimit(Math.Abs((long)line));
            // Negative indices count from the explicit end, before auto-placement
            // creates implicit tracks. Coordinates may precede the explicit start.
            long coordinate = explicitStart + (line > 0 ? (long)line - 1 : (long)explicitTrackCount + line + 1);
            EnsureGridPlacementLimit(Math.Abs(coordinate));
            return new GridLine(GridLineKind.Line, (int)coordinate);
        }
        string areaEdge = normalized + (property.EndsWith("-start", StringComparison.Ordinal) ? "-start" : "-end");
        if (lineNames.TryGetValue(areaEdge, out int areaLine)) return new GridLine(GridLineKind.Line, areaLine);
        if (lineNames.TryGetValue(normalized, out int namedLine)) return new GridLine(GridLineKind.Line, namedLine);

        ReportUnsupportedGridValue(source, property + "=" + value);
        return GridLine.Auto;
    }

    private static GridAxisPlacement ClampGridAxisPlacement(int? requestedStart, int span, int trackCount) {
        if (trackCount <= 0) return new GridAxisPlacement(requestedStart, span);
        if (!requestedStart.HasValue) return new GridAxisPlacement(null, Math.Min(span, trackCount));
        int end = (int)Math.Min(trackCount, Math.Max(1L, (long)requestedStart.Value + span));
        int start = Math.Min(trackCount - 1, Math.Max(0, requestedStart.Value));
        return new GridAxisPlacement(start, Math.Max(1, end - start));
    }

    private int? OffsetGridPosition(int? position, int leadingTracks) {
        if (!position.HasValue) return null;
        long offset = Math.Max(0L, (long)position.Value + leadingTracks);
        EnsureGridPlacementLimit(offset);
        return (int)offset;
    }

    private int FindGridColumn(HashSet<long> occupied, int row, int rowSpan, int columnSpan, int columnCount) {
        for (int column = 0; column + columnSpan <= columnCount; column++) {
            if (CanPlaceGridArea(occupied, row, column, rowSpan, columnSpan)) return column;
        }
        return columnCount;
    }

    private int FindGridRow(
        HashSet<long> occupied,
        Dictionary<(int Column, int RowSpan, int ColumnSpan), (int Row, int Column)> searches,
        int column,
        int rowSpan,
        int columnSpan) {
        var area = (column, rowSpan, columnSpan);
        searches.TryGetValue(area, out (int Row, int Column) start);
        for (int row = start.Row; ; row++) {
            if (!CanPlaceGridArea(occupied, row, column, rowSpan, columnSpan)) continue;
            searches[area] = (row, column);
            return row;
        }
    }

    private void FindAutomaticGridPosition(HashSet<long> occupied, int rowSpan, int columnSpan, int columnCount, ref int row, ref int column) {
        for (;;) {
            if (column + columnSpan <= columnCount && CanPlaceGridArea(occupied, row, column, rowSpan, columnSpan)) return;
            column++;
            if (column + columnSpan > columnCount) {
                row++;
                column = 0;
            }
        }
    }

    private void FindAutomaticGridPositionColumn(HashSet<long> occupied, int rowSpan, int columnSpan, int rowCount, ref int row, ref int column) {
        for (;;) {
            if (row + rowSpan <= rowCount && CanPlaceGridArea(occupied, row, column, rowSpan, columnSpan)) return;
            row++;
            if (row + rowSpan > rowCount) {
                column++;
                row = 0;
            }
        }
    }

    private bool CanPlaceGridArea(HashSet<long> occupied, int row, int column, int rowSpan, int columnSpan) {
        for (int rowOffset = 0; rowOffset < rowSpan; rowOffset++) {
            for (int columnOffset = 0; columnOffset < columnSpan; columnOffset++) {
                ChargeLayoutOperation("CSS grid placement");
                if (occupied.Contains(GridCellKey(row + rowOffset, column + columnOffset))) return false;
            }
        }
        return true;
    }

    private void MarkGridArea(HashSet<long> occupied, int row, int column, int rowSpan, int columnSpan) {
        for (int rowOffset = 0; rowOffset < rowSpan; rowOffset++) {
            for (int columnOffset = 0; columnOffset < columnSpan; columnOffset++) {
                ChargeLayoutOperation("CSS grid placement");
                occupied.Add(GridCellKey(row + rowOffset, column + columnOffset));
            }
        }
    }

    private static long GridCellKey(int row, int column) => ((long)row << 32) | (uint)column;

    private int GridPlacementEnd(int start, int span) {
        long end = (long)start + span;
        EnsureGridPlacementLimit(end);
        return (int)end;
    }

    private void EnsureGridPlacementLimit(long count) {
        if (count <= _options.MaxGridTracks) return;
        throw HtmlDomLimit.Exceeded(
            HtmlRenderDiagnosticCodes.GridTrackLimitExceeded,
            "Grid placement exceeded the configured maximum track count.",
            nameof(HtmlRenderOptions.MaxGridTracks),
            count,
            _options.MaxGridTracks);
    }

    private enum GridLineKind {
        Auto,
        Line,
        Span
    }

    private readonly struct GridLine {
        internal GridLine(GridLineKind kind, int value) {
            Kind = kind;
            Value = value;
        }
        internal static GridLine Auto => new GridLine(GridLineKind.Auto, 0);
        internal GridLineKind Kind { get; }
        internal int Value { get; }
    }

    private readonly struct GridAxisPlacement {
        internal GridAxisPlacement(int? start, int span) {
            Start = start;
            Span = span;
        }
        internal int? Start { get; }
        internal int Span { get; }
    }

    private sealed class GridItem {
        internal GridItem(FlexItem item, int? requestedRow, int? requestedColumn, int rowSpan, int columnSpan) {
            Item = item;
            RequestedRow = requestedRow;
            RequestedColumn = requestedColumn;
            RowSpan = rowSpan;
            ColumnSpan = columnSpan;
            HasExplicitWidth = item.Style.ExplicitWidth.HasValue || item.Style.IntrinsicWidth.HasValue;
            HasExplicitHeight = HasAuthoredHeight(item.Style);
        }
        internal FlexItem Item { get; }
        internal int? RequestedRow { get; set; }
        internal int? RequestedColumn { get; set; }
        internal int RowSpan { get; set; }
        internal int ColumnSpan { get; set; }
        internal int Row { get; set; }
        internal int Column { get; set; }
        internal bool HasExplicitWidth { get; }
        internal bool HasExplicitHeight { get; }
        internal HtmlRenderFlowBlock? Block { get; set; }
        internal double OffsetX { get; set; }
        internal double OffsetY { get; set; }
    }
}
