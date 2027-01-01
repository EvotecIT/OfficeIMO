using PdfCore = OfficeIMO.Pdf;
using PptCore = OfficeIMO.PowerPoint;

namespace OfficeIMO.Pdf.PowerPoint;

public static partial class PdfPowerPointConverterExtensions {
    private const double EditableCellHorizontalPaddingPoints = 4D;
    private const double EditableCellVerticalPaddingPoints = 1.5D;

    private static double ScaleEditableFontSize(double fontSize, double scale) =>
        Math.Min(4000D, Math.Max(1D, fontSize * scale));

    private static double GetEditableTypographyScale(PdfCore.PdfLogicalPage page, double placementScale) =>
        placementScale * page.UserUnit.GetValueOrDefault(1D);

    private static void ApplyEditableTableTypography(
        PptCore.PowerPointTable table,
        PdfCore.PdfLogicalPage page,
        PdfCore.PdfLogicalTable sourceTable,
        double scale,
        bool isContinuation,
        CancellationToken cancellationToken) {
        double scaledFontSize = ScaleEditableFontSize(GetMedianTableFontSize(page, sourceTable), scale);
        if (isContinuation) scaledFontSize = Math.Max(10D, scaledFontSize);
        int fontSize = (int)Math.Round(scaledFontSize);
        fontSize = Math.Max(1, fontSize);
        for (int rowIndex = 0; rowIndex < table.RowCount; rowIndex++) {
            for (int columnIndex = 0; columnIndex < table.ColumnCount; columnIndex++) {
                cancellationToken.ThrowIfCancellationRequested();
                PptCore.PowerPointTableCell cell = table.GetCell(rowIndex, columnIndex);
                cell.FontSize = OfficeLength.Points(fontSize);
                // Room on both sides keeps a right-aligned figure from touching the next column's text.
                cell.PaddingLeft = OfficeLength.Points(EditableCellHorizontalPaddingPoints);
                cell.PaddingRight = OfficeLength.Points(EditableCellHorizontalPaddingPoints);
                cell.PaddingTop = OfficeLength.Points(EditableCellVerticalPaddingPoints);
                cell.PaddingBottom = OfficeLength.Points(EditableCellVerticalPaddingPoints);
                cell.VerticalAlignment = global::OfficeIMO.OfficeTextVerticalAlignment.Top;
                cell.TextAutoFit = PptCore.PowerPointTextAutoFit.Normal;
            }
        }
    }

    /// <summary>
    /// Sets the columns and rows where the page draws them: along the edges of cell fills and rules when these give the
    /// whole grid, otherwise where the text of each column starts.
    /// </summary>
    private static void ApplySourceGrid(
        PptCore.PowerPointTable table,
        PdfCore.PdfLogicalPage page,
        PdfCore.PdfLogicalTable source,
        TableSegment segment,
        EditableBounds bounds,
        CellShape[] shapes,
        EditablePagePlacement placement) {
        if (page.RotationDegrees != 0) return;
        double right = bounds.Left + bounds.Width, bottom = bounds.Top + bounds.Height;
        const double Tolerance = 2D;
        EditableBounds[] cells = shapes.Select(static shape => shape.Bounds).Where(shape => shape.Left >= bounds.Left - Tolerance && shape.Left + shape.Width <= right + Tolerance &&
            shape.Top >= bounds.Top - Tolerance && shape.Top + shape.Height <= bottom + Tolerance).ToArray();
        double[] columnEdges = CollectEdges(cells.Where(static cell => cell.Height > Tolerance).SelectMany(static cell => new[] { cell.Left, cell.Left + cell.Width }), bounds.Left, right, table.ColumnCount);
        double[] rowEdges = CollectEdges(cells.Where(static cell => cell.Width > Tolerance).SelectMany(static cell => new[] { cell.Top, cell.Top + cell.Height }), bounds.Top, bottom, table.RowCount);
        double sidePadding = EditableCellHorizontalPaddingPoints;
        if (segment.ColumnStartIndex == 0 && source.Columns.Count == table.ColumnCount) {
            if (columnEdges.Length == 0) {
                double[] starts = FindColumnStarts(page, source, out double gap, out double textEnd) ?? source.Columns.Select(column => column.VisualBounds?.Left ?? page.TransformBoundsToVisual(column.From, source.YBottom, column.From + 1D, source.YBottom + 1D).Left).ToArray();
                // Columns that stand close together have no room for the whole padding beside their text.
                if (gap * placement.Scale < EditableCellHorizontalPaddingPoints * 2D) sidePadding *= 0.5D;
                // The last column holds its text, which can reach past the edge that the reader found.
                right = Math.Max(right, Math.Min(placement.MapX(textEnd) + sidePadding * 1.5D, right + bounds.Width * 0.1D));
                columnEdges = starts.Select((start, index) => index == 0 ? bounds.Left : placement.MapX(start) - sidePadding).Append(right).ToArray();
            }
            // A column narrower than its padding would break words, so such a grid keeps the measured widths.
            if (Enumerable.Range(0, table.ColumnCount).All(index => columnEdges[index + 1] - columnEdges[index] > EditableCellHorizontalPaddingPoints * 3D)) {
                for (int index = 0; index < table.ColumnCount; index++) table.SetColumnWidth(index, OfficeLength.Points(columnEdges[index + 1] - columnEdges[index]));
                bounds = bounds with { Left = columnEdges[0], Width = columnEdges[table.ColumnCount] - columnEdges[0] };
            }
        }
        if (rowEdges.Length == 0) rowEdges = FindRowEdges(page, source, segment, table.RowCount, placement);
        if (rowEdges.Length > 0) {
            for (int index = 0; index < table.RowCount; index++) table.SetRowHeight(index, OfficeLength.Points(rowEdges[index + 1] - rowEdges[index]));
            bounds = bounds with { Top = rowEdges[0], Height = rowEdges[table.RowCount] - rowEdges[0] };
        }
        table.Position(OfficeLength.Points(bounds.Left), OfficeLength.Points(bounds.Top));
        table.Resize(OfficeLength.Points(bounds.Width), OfficeLength.Points(bounds.Height));
        EditableBounds[] white = shapes.Where(static shape => shape.IsWhite).Select(static shape => shape.Bounds).Where(cells.Contains).ToArray();
        bool readsSource = source.CoordinateSpace == PdfCore.PdfTableCoordinateSpace.PdfUserSpace && source.Rows.Count == table.RowCount && source.Columns.Count == table.ColumnCount;
        double cellTop = bounds.Top;
        for (int row = 0; row < table.RowCount; row++) {
            double cellLeft = bounds.Left, rowHeight = table.GetRowHeight(row).ToPoints();
            for (int column = 0; column < table.ColumnCount; column++) {
                PptCore.PowerPointTableCell cell = table.GetCell(row, column);
                double columnWidth = table.GetColumnWidth(column).ToPoints();
                // White cells hide what lies behind the table.
                if (!cell.FillColor.HasValue && white.Any(fill => fill.ContainsCenterOf(new EditableBounds(cellLeft, cellTop, columnWidth, rowHeight)))) cell.FillColor = OfficeColor.White;
                cell.PaddingLeft = cell.PaddingRight = OfficeLength.Points(readsSource ? GetSidePadding(page, source, row, column, cellLeft, columnWidth, placement, sidePadding) : sidePadding);
                cellLeft += columnWidth;
                // Rows set tighter than text with padding needs would push the table down over what follows it.
                double free = rowHeight - (cell.FontSize?.ToPoints() ?? 0D) * 1.2D;
                double padding = Math.Max(0D, Math.Min(EditableCellVerticalPaddingPoints, free / 2D));
                cell.PaddingTop = OfficeLength.Points(padding);
                cell.PaddingBottom = OfficeLength.Points(padding);
            }
            cellTop += rowHeight;
        }
        // Some fonts have higher lines than that, and every row would then push the ones below it down.
        if (PptCore.PowerPointSlideImageRenderer.MeasureShownTableHeight(table) > bounds.Height + 0.5D) {
            for (int row = 0; row < table.RowCount; row++) {
                for (int column = 0; column < table.ColumnCount; column++) table.GetCell(row, column).PaddingTop = table.GetCell(row, column).PaddingBottom = OfficeLength.Zero;
            }
        }
    }

    /// <summary>
    /// Lines that fill their cell on the page, as in the heading of a narrow column, would wrap earlier with the usual padding.
    /// The letters that replace those of the page can be a little wider, so that they get nearly the whole column.
    /// </summary>
    private static double GetSidePadding(PdfCore.PdfLogicalPage page, PdfCore.PdfLogicalTable source, int row, int column, double left, double width, EditablePagePlacement placement, double usual) {
        if (source.Layout?.GetText(row, column) is not { Lines: > 1 } text) return usual;
        PdfCore.PdfVisualBounds visual = page.TransformBoundsToVisual(text.Left, text.LastLine, text.Right, text.FirstLine);
        double free = width - (visual.Right - visual.Left) * placement.Scale;
        // A heading over several columns says nothing about one of them, and text with the usual distance from the edge wraps as on the page.
        bool fills = free >= -EditableCellHorizontalPaddingPoints && free < usual * 2D && placement.MapX(visual.Left) - left < EditableCellHorizontalPaddingPoints - 0.5D;
        return fills ? Math.Min(usual, 1D) : usual;
    }

    // Without drawn edges a row starts right above its text, so that wider gaps, as below a header, stay where they are.
    private static double[] FindRowEdges(PdfCore.PdfLogicalPage page, PdfCore.PdfLogicalTable table, TableSegment segment, int rowCount, EditablePagePlacement placement) {
        if (table.Layout is not { } layout || table.CoordinateSpace != PdfCore.PdfTableCoordinateSpace.PdfUserSpace || rowCount != table.Rows.Count || segment.ColumnStartIndex != 0) return Array.Empty<double>();
        var edges = new double[rowCount + 1];
        for (int row = 0; row < rowCount; row++) {
            PdfCore.PdfLogicalTableCellText[] texts = Enumerable.Range(0, table.Columns.Count).Select(column => layout.GetText(row, column)).Where(static text => text.HasValue).Select(static text => text!.Value).ToArray();
            if (texts.Length == 0) return Array.Empty<double>();
            double size = texts.Max(static text => text.FontSize);
            edges[row] = placement.MapY(page.TransformBoundsToVisual(table.Columns[0].From, texts.Max(static text => text.FirstLine), table.Columns[0].From + 1D, texts.Max(static text => text.FirstLine) + size * 0.95D).Top);
            edges[row + 1] = placement.MapY(page.TransformBoundsToVisual(table.Columns[0].From, texts.Min(static text => text.LastLine) - size * 0.35D, table.Columns[0].From + 1D, texts.Min(static text => text.LastLine)).Bottom);
            if (edges[row + 1] - edges[row] < size * placement.Scale || row > 0 && edges[row] - edges[row - 1] < size * placement.Scale) return Array.Empty<double>();
        }
        return edges;
    }

    // The widest gaps that run through all rows separate the columns; a cell that spans columns leaves too few of them.
    private static double[]? FindColumnStarts(PdfCore.PdfLogicalPage page, PdfCore.PdfLogicalTable table, out double gap, out double end) {
        gap = 0D;
        end = 0D;
        (double Left, double Right)[] text = page.TextBlocks.SelectMany(static line => line.Spans)
            .Where(span => span.Y >= table.YBottom - 1D && span.Y <= table.YTop && span.X >= table.Columns[0].From - 1D && span.X <= table.Columns[table.Columns.Count - 1].To && span.Advance > 0D && Math.Abs(span.RotationDegrees) < 0.01D && !string.IsNullOrWhiteSpace(span.Text))
            .Select(span => page.TransformBoundsToVisual(span.X, span.Y, span.X + span.Advance, span.Y + 1D)).Select(static bounds => (bounds.Left, bounds.Right))
            .OrderBy(static bounds => bounds.Left).ToArray();
        if (text.Length == 0) return null;
        end = text.Max(static bounds => bounds.Right);
        var gaps = new List<(double Width, double End)>();
        double covered = text[0].Right;
        foreach ((double left, double right) in text) {
            if (left - covered > 3D) gaps.Add((left - covered, left));
            covered = Math.Max(covered, right);
        }
        int count = table.Columns.Count - 1;
        if (count == 0 || gaps.Count < count) return null;
        (double Width, double End)[] widest = gaps.OrderByDescending(static candidate => candidate.Width).Take(count).ToArray();
        gap = widest[count - 1].Width;
        return widest.Select(static candidate => candidate.End).OrderBy(static start => start).Prepend(text[0].Left).ToArray();
    }

    // Returns nothing unless the edges give each row or column of the table; those of only some don't say how large the others are.
    private static double[] CollectEdges(IEnumerable<double> positions, double start, double end, int count) {
        var edges = new List<double>();
        foreach (double position in positions.OrderBy(static value => value)) {
            if (edges.Count == 0 || position - edges[edges.Count - 1] > 3D) edges.Add(position);
        }
        double tolerance = (end - start) / count * 0.5D;
        return edges.Count == count + 1 && edges[0] - start <= tolerance && end - edges[count] <= tolerance ? edges.ToArray() : Array.Empty<double>();
    }

    private static double GetMedianTableFontSize(
        PdfCore.PdfLogicalPage page,
        PdfCore.PdfLogicalTable table) {
        var sizes = new List<double>();
        for (int blockIndex = 0; blockIndex < page.TextBlocks.Count; blockIndex++) {
            PdfCore.PdfLogicalTextBlock block = page.TextBlocks[blockIndex];
            if (block.FontSize > 0D && IsTextInsideTableBounds(block, page, table)) {
                sizes.Add(block.FontSize);
            }
        }
        if (sizes.Count == 0) return 10D;
        sizes.Sort();
        int middle = sizes.Count / 2;
        return (sizes.Count & 1) == 0
            ? (sizes[middle - 1] + sizes[middle]) / 2D
            : sizes[middle];
    }

    private static bool IsTextInsideTableBounds(
        PdfCore.PdfLogicalTextBlock block,
        PdfCore.PdfLogicalPage page,
        PdfCore.PdfLogicalTable table) {
        if (block.VisualBounds is PdfCore.PdfLogicalVisualBounds blockBounds &&
            table.VisualBounds is PdfCore.PdfLogicalVisualBounds tableBounds) {
            double centerX = (blockBounds.Left + blockBounds.Right) / 2D;
            double centerY = (blockBounds.Top + blockBounds.Bottom) / 2D;
            return centerX >= tableBounds.Left && centerX <= tableBounds.Right &&
                centerY >= tableBounds.Top && centerY <= tableBounds.Bottom;
        }
        if (table.Columns.Count == 0) return false;
        (double left, double bottom, double right, double top) = table.GetUserBounds(page);
        return block.BaselineY >= bottom && block.BaselineY <= top && block.XEnd >= left && block.XStart <= right;
    }
}
