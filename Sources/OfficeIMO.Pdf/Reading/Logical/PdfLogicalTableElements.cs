namespace OfficeIMO.Pdf;

/// <summary>
/// Detected leader row such as a table-of-contents or label/value row.
/// </summary>
public sealed class PdfLogicalLeaderRow : IPdfLogicalElement {
    internal PdfLogicalLeaderRow(int pageNumber, string label, string value) {
        PageNumber = pageNumber;
        Label = label;
        Value = value;
    }

    /// <inheritdoc />
    public int PageNumber { get; }

    /// <inheritdoc />
    public PdfLogicalElementKind Kind => PdfLogicalElementKind.LeaderRow;

    /// <summary>Leader row label.</summary>
    public string Label { get; }

    /// <summary>Leader row trailing value.</summary>
    public string Value { get; }
}

/// <summary>
/// Detected table-like region with simple geometry.
/// </summary>
/// <remarks>Native page coordinates use default user-space units: one unit is /UserUnit physical points (1/72 inch each), defaulting to 1. Local text/font and matrix values retain their native coordinate spaces. Explicit visual projections use their documented coordinates.</remarks>
public sealed class PdfLogicalTable : IPdfLogicalElement {
    private IReadOnlyList<PdfLogicalTableCell>? _cells;

    private PdfLogicalTable(
        int pageNumber,
        string kind,
        double yTop,
        double yBottom,
        IReadOnlyList<PdfLogicalTableColumn> columns,
        IReadOnlyList<IReadOnlyList<string>> rows,
        PdfLogicalContentSourceKind sourceKind = PdfLogicalContentSourceKind.Native,
        PdfTableCoordinateSpace coordinateSpace = PdfTableCoordinateSpace.PdfUserSpace,
        PdfLogicalVisualBounds? visualBounds = null,
        double? confidence = null,
        IReadOnlyList<PdfInferenceEvidence>? evidence = null,
        IReadOnlyList<PdfUnderstandingLine>? sourceLines = null,
        string? leadingCaption = null) {
        PageNumber = pageNumber;
        DetectionKind = kind;
        YTop = yTop;
        YBottom = yBottom;
        Columns = columns;
        Rows = rows;
        SourceKind = sourceKind;
        CoordinateSpace = coordinateSpace;
        VisualBounds = visualBounds;
        SourceLines = sourceLines ?? Array.Empty<PdfUnderstandingLine>();
        LeadingCaption = leadingCaption;
        if (confidence.HasValue && evidence is not null) {
            Confidence = PdfInference.Clamp(confidence.Value);
            Evidence = evidence;
            return;
        }

        int expectedCells = rows.Count * columns.Count;
        int filledCells = rows.Sum(static row => row.Count(static cell => !string.IsNullOrWhiteSpace(cell)));
        double completeness = expectedCells == 0 ? 0D : (double)filledCells / expectedCells;
        Confidence = PdfInference.Clamp(confidence ?? ((columns.Count > 1 ? 0.45D : 0.2D) + (completeness * 0.45D) + (visualBounds is not null || yTop > yBottom ? 0.1D : 0D)));
        Evidence = evidence ?? new[] {
            new PdfInferenceEvidence("table-detection-kind", "The table was produced by the " + kind + " detector.", 0.5D),
            new PdfInferenceEvidence("table-cell-completeness", "Filled-cell completeness is " + completeness.ToString("0.###", System.Globalization.CultureInfo.InvariantCulture) + ".", (completeness * 2D) - 1D),
            new PdfInferenceEvidence("table-column-geometry", columns.Count > 1 ? "Multiple column boundaries were detected." : "Fewer than two column boundaries were detected.", columns.Count > 1 ? 0.7D : -0.5D)
        };
    }

    /// <inheritdoc />
    public int PageNumber { get; }

    /// <inheritdoc />
    public PdfLogicalElementKind Kind => PdfLogicalElementKind.Table;

    /// <summary>Detection heuristic that produced the table.</summary>
    public string DetectionKind { get; }

    /// <summary>Top Y coordinate in <see cref="CoordinateSpace"/>.</summary>
    public double YTop { get; }

    /// <summary>Bottom Y coordinate in <see cref="CoordinateSpace"/>.</summary>
    public double YBottom { get; }

    /// <summary>Detected table columns in <see cref="CoordinateSpace"/>.</summary>
    public IReadOnlyList<PdfLogicalTableColumn> Columns { get; }

    /// <summary>Extracted table rows.</summary>
    public IReadOnlyList<IReadOnlyList<string>> Rows { get; }

    /// <summary>Extracted table cells with row and column indexes.</summary>
    public IReadOnlyList<PdfLogicalTableCell> Cells {
        get {
            IReadOnlyList<PdfLogicalTableCell>? cells = Volatile.Read(ref _cells);
            if (cells is not null) return cells;
            cells = BuildCells();
            return Interlocked.CompareExchange(ref _cells, cells, null) ?? cells;
        }
    }
    /// <summary>Whether table evidence came from native PDF operations or accepted OCR geometry.</summary>
    public PdfLogicalContentSourceKind SourceKind { get; }
    /// <summary>Coordinate system used by the table bounds and columns.</summary>
    public PdfTableCoordinateSpace CoordinateSpace { get; }
    /// <summary>Direct top-left visual geometry when the detector operates on rendered OCR coordinates.</summary>
    public PdfLogicalVisualBounds? VisualBounds { get; }
    /// <summary>Normalized table-detection confidence.</summary>
    public double Confidence { get; }
    /// <summary>Evidence supporting the table detection.</summary>
    public IReadOnlyList<PdfInferenceEvidence> Evidence { get; }
    internal IReadOnlyList<PdfUnderstandingLine> SourceLines { get; }
    internal string? LeadingCaption { get; }
    /// <summary>Tagged table and page segment the rows were rebuilt from; null for geometric tables.</summary>
    internal PdfTaggedTableSegment? TaggedSegment { get; init; }

    /// <summary>Merged cells from the structure tags or from the rules drawn on the page.</summary>
    internal IReadOnlyList<PdfTableCellSpan> CellSpans { get; init; } = Array.Empty<PdfTableCellSpan>();

    /// <summary>Per-row, per-column visible cell styling read from the source page, when it was analyzed.</summary>
    internal IReadOnlyList<IReadOnlyList<PdfLogicalTableCellStyle?>>? CellStyles { get; set; }

    /// <summary>Rules and merged cells read from the source page, when it was analyzed.</summary>
    internal PdfLogicalTableLayout? Layout { get; set; }

    /// <summary>
    /// The table's bounds in user space, where the positions of words and text blocks are, whatever
    /// <see cref="CoordinateSpace"/> the table itself uses.
    /// </summary>
    internal (double Left, double Bottom, double Right, double Top) GetUserBounds(PdfLogicalPage page) {
        double left = Columns.Count == 0 ? 0D : Columns.Min(static column => Math.Min(column.From, column.To));
        double right = Columns.Count == 0 ? 0D : Columns.Max(static column => Math.Max(column.From, column.To));
        double low = Math.Min(YTop, YBottom), high = Math.Max(YTop, YBottom);
        if (CoordinateSpace == PdfTableCoordinateSpace.PdfUserSpace) return (left, low, right, high);
        PdfVisualBounds user = VisualBounds is PdfLogicalVisualBounds visual
            ? page.TransformVisualBoundsToUser(visual.Left, visual.Top, visual.Right, visual.Bottom)
            : page.TransformVisualBoundsToUser(left, low, right, high);
        return (user.Left, Math.Min(user.Top, user.Bottom), user.Right, Math.Max(user.Top, user.Bottom));
    }

    internal static PdfLogicalTable From(int pageNumber, PdfStructuredTable table) {
        var columns = new List<PdfLogicalTableColumn>(table.Columns.Count);
        for (int i = 0; i < table.Columns.Count; i++) {
            columns.Add(new PdfLogicalTableColumn(table.Columns[i].From, table.Columns[i].To, table.Columns[i].VisualBounds));
        }

        var rows = new List<IReadOnlyList<string>>(table.Rows.Count);
        for (int i = 0; i < table.Rows.Count; i++) {
            string[] row = (string[])table.Rows[i].Clone();
            rows.Add(Array.AsReadOnly(row));
        }

        return new PdfLogicalTable(
            pageNumber,
            table.Kind,
            table.YTop,
            table.YBottom,
            columns.AsReadOnly(),
            rows.AsReadOnly(),
            visualBounds: table.VisualBounds, leadingCaption: table.LeadingCaption) { CellSpans = table.GetCellSpans() };
    }

    internal static PdfLogicalTable From(int pageNumber, PdfUnderstandingTableCandidate table) {
        var columns = table.Columns
            .Select(static column => new PdfLogicalTableColumn(column.From, column.To, column.VisualBounds))
            .ToArray();
        return new PdfLogicalTable(
            pageNumber,
            table.DetectionKind,
            table.YTop,
            table.YBottom,
            Array.AsReadOnly(columns),
            table.Rows,
            table.SourceKind,
            table.CoordinateSpace,
            table.VisualBounds,
            table.Confidence,
            table.Evidence,
            table.SourceLines,
            table.LeadingCaption) {
            TaggedSegment = table.TaggedSegment,
            CellSpans = table.TaggedSegment?.Spans ?? table.DrawnCellSpans
        };
    }

    private IReadOnlyList<PdfLogicalTableCell> BuildCells() {
        int cellCount = 0;
        for (int rowIndex = 0; rowIndex < Rows.Count; rowIndex++) {
            cellCount = checked(cellCount + Rows[rowIndex].Count);
        }
        if (cellCount == 0) return Array.Empty<PdfLogicalTableCell>();

        var cells = new List<PdfLogicalTableCell>(cellCount);
        Dictionary<(int Row, int Column), PdfTableCellSpan>? spanOrigins = null;
        HashSet<(int Row, int Column)>? covered = null;
        if (CellSpans.Count > 0) {
            spanOrigins = new Dictionary<(int Row, int Column), PdfTableCellSpan>(CellSpans.Count);
            covered = new HashSet<(int Row, int Column)>();
            foreach (PdfTableCellSpan span in CellSpans) {
                spanOrigins[(span.Row, span.Column)] = span;
                for (int row = span.Row; row < span.Row + span.RowSpan; row++) {
                    for (int column = span.Column; column < span.Column + span.ColumnSpan; column++) {
                        if (row != span.Row || column != span.Column) covered.Add((row, column));
                    }
                }
            }
        }
        for (int rowIndex = 0; rowIndex < Rows.Count; rowIndex++) {
            IReadOnlyList<string> row = Rows[rowIndex];
            for (int columnIndex = 0; columnIndex < row.Count; columnIndex++) {
                PdfLogicalTableColumn? column = columnIndex < Columns.Count ? Columns[columnIndex] : null;
                if (spanOrigins is not null && spanOrigins.TryGetValue((rowIndex, columnIndex), out PdfTableCellSpan span)) {
                    cells.Add(new PdfLogicalTableCell(PageNumber, rowIndex, columnIndex, row[columnIndex], column,
                        span.RowSpan, span.ColumnSpan));
                } else {
                    cells.Add(new PdfLogicalTableCell(PageNumber, rowIndex, columnIndex, row[columnIndex], column,
                        isCoveredBySpan: covered?.Contains((rowIndex, columnIndex)) == true));
                }
            }
        }
        return cells.AsReadOnly();
    }

}

/// <summary>
/// Extracted table cell with row and column indexes.
/// </summary>
public sealed class PdfLogicalTableCell {
    internal PdfLogicalTableCell(int pageNumber, int rowIndex, int columnIndex, string text, PdfLogicalTableColumn? column,
        int rowSpan = 1, int columnSpan = 1, bool isCoveredBySpan = false) {
        PageNumber = pageNumber;
        RowIndex = rowIndex;
        ColumnIndex = columnIndex;
        Text = text;
        Column = column;
        RowSpan = rowSpan;
        ColumnSpan = columnSpan;
        IsCoveredBySpan = isCoveredBySpan;
    }

    /// <summary>One-based source page number.</summary>
    public int PageNumber { get; }

    /// <summary>Zero-based row index within the detected table.</summary>
    public int RowIndex { get; }

    /// <summary>Zero-based column index within the detected table row.</summary>
    public int ColumnIndex { get; }

    /// <summary>Extracted cell text.</summary>
    public string Text { get; }

    /// <summary>Detected column geometry when available.</summary>
    public PdfLogicalTableColumn? Column { get; }

    /// <summary>Rows this cell occupies, from tagged-PDF RowSpan or the rules drawn around it; 1 for ordinary cells.</summary>
    public int RowSpan { get; }

    /// <summary>Columns this cell occupies, from tagged-PDF ColSpan or the rules drawn around it; 1 for ordinary cells.</summary>
    public int ColumnSpan { get; }

    /// <summary>True for an empty grid position covered by a cell spanning from above or from the left.</summary>
    public bool IsCoveredBySpan { get; }
}

/// <summary>
/// Detected table column geometry.
/// </summary>
/// <remarks>Native page coordinates use default user-space units: one unit is /UserUnit physical points (1/72 inch each), defaulting to 1. Local text/font and matrix values retain their native coordinate spaces. Explicit visual projections use their documented coordinates.</remarks>
public sealed class PdfLogicalTableColumn {
    internal PdfLogicalTableColumn(double from, double to, PdfLogicalVisualBounds? visualBounds = null) {
        From = from;
        To = to;
        VisualBounds = visualBounds;
    }

    /// <summary>Left X coordinate in the owning table's coordinate space.</summary>
    public double From { get; }

    /// <summary>Right X coordinate in the owning table's coordinate space.</summary>
    public double To { get; }

    /// <summary>
    /// Complete column strip in top-left visual page coordinates when available. Use both axes
    /// for quarter-turn tables, whose columns can have identical <see cref="From"/> and <see cref="To"/> values.
    /// </summary>
    public PdfLogicalVisualBounds? VisualBounds { get; }
}
