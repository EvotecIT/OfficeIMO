namespace OfficeIMO.Pdf;

internal static partial class PdfWriter {
    /// <summary>
    /// The device grid of one page, which borders and shading share with the text. Positions across the page count from
    /// <paramref name="OriginX"/>, the left margin.
    /// </summary>
    private readonly record struct PaintGrid(PdfTextPlacement Placement, double PageWidth, double PageHeight, double OriginX) {
        internal static PaintGrid? For(PdfCreateOptions options) =>
            options.TextPlacement is { } placement ? new PaintGrid(placement, options.PageWidth.ToPoints(), options.PageHeight.ToPoints(), options.MarginLeft.ToPoints()) : null;

        private double Column(double x) => Placement.GetColumn(x, OriginX);

        // Rows count from the top of the page.
        private double Row(double y) => Placement.GetGridLine(PageHeight - y);

        private double X(double column) => Placement.GetX(column, PageWidth);

        private double Y(double row) => Placement.GetY(row, PageHeight);

        // A rule across the rows is centred on the column of its position, by whole steps.
        private double RuleColumn(double x, double strokeWidth) =>
            Placement.WholeAdvances ? Column(x) - Placement.GetGridLine(strokeWidth / 2D) : Column(x - strokeWidth / 2D);

        private double Steps(double strokeWidth) => Math.Round(Placement.SnapLength(strokeWidth) / Placement.Unit);

        internal double SnapX(double x) => X(Column(x));

        /// <summary>Writes both edges of a rule under or through text on rows. It keeps its distance to the baseline, which is on one already.</summary>
        internal (double Center, double Thickness) SnapRule(double center, double thickness) {
            double row = Placement.GetWrittenGridLine(center + thickness / 2D, PageHeight), top = Y(row), bottom = Y(row + Steps(thickness));
            return ((top + bottom) / 2D, top - bottom);
        }

        /// <summary>Moves a filled area's edges onto the grid.</summary>
        internal void Align(ref double x, ref double y, ref double width, ref double height) {
            double left = SnapX(x), bottom = Y(Row(y));
            width = SnapX(x + width) - left;
            height = Y(Row(y + height)) - bottom;
            x = left;
            y = bottom;
        }

        /// <summary>Fills a solid straight line as a rectangle of whole steps, at least one step thick.</summary>
        internal void FillLine(StringBuilder sb, global::OfficeIMO.OfficeColor color, double strokeWidth, double x1, double y1, double x2, double y2) {
            double thickness = Steps(strokeWidth), left, right, top, bottom;
            if (y1 == y2) {
                left = Column(Math.Min(x1, x2));
                right = Column(Math.Max(x1, x2));
                top = Row(y1 + strokeWidth / 2D);
                bottom = top + thickness;
            } else {
                left = RuleColumn(x1, strokeWidth);
                right = left + thickness;
                top = Row(Math.Max(y1, y2));
                bottom = Row(Math.Min(y1, y2));
            }
            new ContentStreamBuilder(sb)
                .SaveState()
                .FillColor(color)
                .Rectangle(X(left), Y(bottom), X(right) - X(left), Y(top) - Y(bottom))
                .FillPath()
                .RestoreState();
        }

        /// <summary>Fills the outline of a rectangle as four such lines, whose ends meet in full corners.</summary>
        internal void FillFrame(StringBuilder sb, global::OfficeIMO.OfficeColor color, double strokeWidth, double x, double y, double width, double height) {
            double thickness = Steps(strokeWidth), half = strokeWidth / 2D;
            double leftLine = RuleColumn(x, strokeWidth), rightLine = RuleColumn(x + width, strokeWidth), topLine = Row(y + height + half), bottomLine = Row(y + half);
            double left = X(leftLine), innerLeft = X(leftLine + thickness), innerRight = X(rightLine), right = X(rightLine + thickness);
            double top = Y(topLine), innerTop = Y(topLine + thickness), innerBottom = Y(bottomLine), bottom = Y(bottomLine + thickness);
            new ContentStreamBuilder(sb)
                .SaveState()
                .FillColor(color)
                .Rectangle(left, innerTop, right - left, top - innerTop).PathSeparator()
                .Rectangle(innerRight, bottom, right - innerRight, top - bottom).PathSeparator()
                .Rectangle(left, bottom, right - left, innerBottom - bottom).PathSeparator()
                .Rectangle(left, bottom, innerLeft - left, top - bottom)
                .FillPath()
                .RestoreState();
        }
    }

    private sealed partial class LayoutContext {
        // The page's grid goes with everything this context paints, so the shared drawing helpers stay free of page state.
        private PaintGrid? Grid => PaintGrid.For(currentOpts) is { } grid ? grid with { OriginX = (currentPage?.Options ?? currentOpts).MarginLeft.ToPoints() } : null;

        private void DrawRowFill(StringBuilder sb, global::OfficeIMO.OfficeColor color, double x, double y, double w, double h, bool artifact = false) =>
            PdfWriter.DrawRowFill(sb, color, x, y, w, h, artifact, Grid);

        private void DrawVLine(StringBuilder sb, global::OfficeIMO.OfficeColor color, double widthStroke, double x, double yTop, double yBottom, bool artifact = false) =>
            PdfWriter.DrawVLine(sb, color, widthStroke, x, yTop, yBottom, artifact, Grid);

        private void DrawHLine(StringBuilder sb, global::OfficeIMO.OfficeColor color, double widthStroke, double x1, double x2, double y, bool artifact = false) =>
            PdfWriter.DrawHLine(sb, color, widthStroke, x1, x2, y, artifact, Grid);

        private bool DrawPanelBorder(StringBuilder sb, PdfPanelStyle style, double x, double y, double w, double h, bool artifact = false, bool drawTop = true, bool drawBottom = true) =>
            PdfWriter.DrawPanelBorder(sb, style, x, y, w, h, artifact, drawTop, drawBottom, Grid);

        private void DrawCellBorder(StringBuilder sb, PdfCellBorder border, double x, double y, double w, double h, bool artifact = false, double[]? rowSegmentHeights = null, double[]? columnSegmentWidths = null, TableCellContentFrame? diagonalFrame = null, CollapsedTableBorders? collapsedBorders = null) =>
            PdfWriter.DrawCellBorder(sb, border, x, y, w, h, artifact, rowSegmentHeights, columnSegmentWidths, diagonalFrame, collapsedBorders, Grid);

        private void DrawRoundedRowFill(StringBuilder sb, global::OfficeIMO.OfficeColor color, double x, double y, double w, double h, double radius, bool tl, bool tr, bool br, bool bl, bool artifact = false) =>
            PdfWriter.DrawRoundedRowFill(sb, color, x, y, w, h, radius, tl, tr, br, bl, artifact, Grid);

        private void DrawRoundedCellBorder(StringBuilder sb, PdfCellBorder border, double x, double y, double w, double h, double radius, double outerBorderWidth, bool tl, bool tr, bool br, bool bl, bool artifact = false, TableCellContentFrame? diagonalFrame = null, CollapsedTableBorders? collapsedBorders = null) =>
            PdfWriter.DrawRoundedCellBorder(sb, border, x, y, w, h, radius, outerBorderWidth, tl, tr, br, bl, artifact, diagonalFrame, collapsedBorders, Grid);

        private void DrawTableHorizontalLine(StringBuilder sb, global::OfficeIMO.OfficeColor color, double width, double xOrigin, double[] columnWidths, double columnGap, double y, bool[] skipColumns, bool artifact = false) =>
            PdfWriter.DrawTableHorizontalLine(sb, color, width, xOrigin, columnWidths, columnGap, y, skipColumns, artifact, Grid);

        private void DrawTableRowFill(StringBuilder sb, global::OfficeIMO.OfficeColor color, double xOrigin, double[] columnWidths, double columnGap, double y, double height, bool[] skipColumns, bool artifact = false) =>
            PdfWriter.DrawTableRowFill(sb, color, xOrigin, columnWidths, columnGap, y, height, skipColumns, artifact, Grid);

        private void DrawPlainRowBorders(StringBuilder sb, TableBlock table, global::OfficeIMO.OfficeColor color, double widthStroke, int rowIndex, int columns, IReadOnlyList<double> columnWidths, double columnGap, double x, double y, double width, double height, bool artifact) =>
            PdfWriter.DrawPlainRowBorders(sb, table, color, widthStroke, rowIndex, columns, columnWidths, columnGap, x, y, width, height, artifact, Grid);

        private void DrawRoundedRowRect(StringBuilder sb, global::OfficeIMO.OfficeColor color, double widthStroke, double x, double y, double w, double h, double radius, bool tl, bool tr, bool br, bool bl, bool artifact = false) =>
            PdfWriter.DrawRoundedRowRect(sb, color, widthStroke, x, y, w, h, radius, tl, tr, br, bl, artifact, Grid);
    }
}
