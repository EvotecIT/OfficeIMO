namespace OfficeIMO.Pdf;

internal static partial class PdfWriter {
    /// <summary>
    /// The device grid of one page, which borders and shading share with the text. Positions across the page count from
    /// <paramref name="OriginX"/>, the left margin.
    /// </summary>
    private readonly record struct PaintGrid(PdfTextPlacement Placement, double PageWidth, double PageHeight, double OriginX, TableLinePaint? Lines = null) {
        internal static PaintGrid? For(PdfCreateOptions options) =>
            options.TextPlacement is { } placement ? new PaintGrid(placement, options.PageWidth.ToPoints(), options.PageHeight.ToPoints(), options.MarginLeft.ToPoints()) : null;

        private double Column(double x) => Placement.GetColumn(x, OriginX);

        // Rows count from the top of the page.
        private double Row(double y) => Placement.GetGridLine(PageHeight - y);

        private double X(double column) => Placement.GetX(column, PageWidth);

        private double Y(double row) => Placement.GetY(row, PageHeight);

        // A rule across the rows is centred on the column of its position, by whole steps. Word for Mac puts the larger half
        // of an odd number of steps before the column. It measures from the left margin,
        // so a position exactly between two columns goes to the lower one before the margin and to the upper one after it.
        private double RuleColumn(double x, double strokeWidth) =>
            Placement.WholeAdvances ? Column(x) - Placement.GetGridLine(strokeWidth / 2D) : (x < OriginX ? Placement.GetEdgeColumn(x) : Column(x)) - Math.Ceiling(Steps(strokeWidth) / 2D);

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

        internal void AppendRectangle(ContentStreamBuilder content, double left, double top, double right, double bottom) =>
            content.Rectangle(X(left), Y(bottom), X(right) - X(left), Y(top) - Y(bottom));

        /// <summary>Fills a solid straight line as a rectangle of whole steps, at least one step thick.</summary>
        internal void FillLine(StringBuilder sb, global::OfficeIMO.OfficeColor color, double strokeWidth, double x1, double y1, double x2, double y2, bool artifact) {
            double thickness = Steps(strokeWidth);
            bool horizontal = y1 == y2;
            double edge = horizontal ? Row(y1 + strokeWidth / 2D) : RuleColumn(x1, strokeWidth);
            double start = horizontal ? Column(Math.Min(x1, x2)) : Row(Math.Max(y1, y2));
            double end = horizontal ? Column(Math.Max(x1, x2)) : Row(Math.Min(y1, y2));
            if (Lines != null) {
                Lines.Add(color, horizontal, edge, thickness, start, end, artifact);
                return;
            }
            AppendArtifactBegin(sb, artifact);
            ContentStreamBuilder content = new ContentStreamBuilder(sb).SaveState().FillColor(color);
            if (horizontal) AppendRectangle(content, start, edge, end, edge + thickness);
            else AppendRectangle(content, edge, start, edge + thickness, end);
            content.FillPath().RestoreState();
            AppendArtifactEnd(sb, artifact);
        }

        /// <summary>Fills the outline of a rectangle as four such lines, whose ends meet in full corners.</summary>
        internal void FillFrame(StringBuilder sb, global::OfficeIMO.OfficeColor color, double strokeWidth, double x, double y, double width, double height, bool artifact) {
            double thickness = Steps(strokeWidth), half = strokeWidth / 2D;
            double left = RuleColumn(x, strokeWidth), right = RuleColumn(x + width, strokeWidth), top = Row(y + height + half), bottom = Row(y + half);
            if (Lines != null) {
                Lines.Add(color, true, top, thickness, left, right + thickness, artifact);
                Lines.Add(color, false, right, thickness, top, bottom + thickness, artifact);
                Lines.Add(color, true, bottom, thickness, left, right + thickness, artifact);
                Lines.Add(color, false, left, thickness, top, bottom + thickness, artifact);
                return;
            }
            AppendArtifactBegin(sb, artifact);
            ContentStreamBuilder content = new ContentStreamBuilder(sb).SaveState().FillColor(color);
            AppendRectangle(content, left, top, right + thickness, top + thickness);
            content.PathSeparator();
            AppendRectangle(content, right, top, right + thickness, bottom + thickness);
            content.PathSeparator();
            AppendRectangle(content, left, bottom, right + thickness, bottom + thickness);
            content.PathSeparator();
            AppendRectangle(content, left, top, left + thickness, bottom + thickness);
            content.FillPath().RestoreState();
            AppendArtifactEnd(sb, artifact);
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

        private void DrawTableVerticalLine(StringBuilder sb, global::OfficeIMO.OfficeColor color, double widthStroke, double x, double yTop, double yBottom, bool artifact = false) =>
            PdfWriter.DrawVLine(sb, color, widthStroke, x, yTop, yBottom, artifact, TableGrid);

        private bool DrawPanelBorder(StringBuilder sb, PdfPanelStyle style, double x, double y, double w, double h, bool artifact = false, bool drawTop = true, bool drawBottom = true) =>
            PdfWriter.DrawPanelBorder(sb, style, x, y, w, h, artifact, drawTop, drawBottom, Grid);

        private void DrawCellBorder(StringBuilder sb, PdfCellBorder border, double x, double y, double w, double h, bool artifact = false, double[]? rowSegmentHeights = null, double[]? columnSegmentWidths = null, TableCellContentFrame? diagonalFrame = null, CollapsedTableBorders? collapsedBorders = null) =>
            PdfWriter.DrawCellBorder(sb, border, x, y, w, h, artifact, rowSegmentHeights, columnSegmentWidths, diagonalFrame, collapsedBorders, TableGrid);

        private void DrawRoundedRowFill(StringBuilder sb, global::OfficeIMO.OfficeColor color, double x, double y, double w, double h, double radius, bool tl, bool tr, bool br, bool bl, bool artifact = false) =>
            PdfWriter.DrawRoundedRowFill(sb, color, x, y, w, h, radius, tl, tr, br, bl, artifact, Grid);

        private void DrawRoundedCellBorder(StringBuilder sb, PdfCellBorder border, double x, double y, double w, double h, double radius, double outerBorderWidth, bool tl, bool tr, bool br, bool bl, bool artifact = false, TableCellContentFrame? diagonalFrame = null, CollapsedTableBorders? collapsedBorders = null) =>
            PdfWriter.DrawRoundedCellBorder(sb, border, x, y, w, h, radius, outerBorderWidth, tl, tr, br, bl, artifact, diagonalFrame, collapsedBorders, TableGrid);

        private void DrawTableHorizontalLine(StringBuilder sb, global::OfficeIMO.OfficeColor color, double width, double xOrigin, double[] columnWidths, double columnGap, double y, bool[] skipColumns, bool artifact = false) =>
            PdfWriter.DrawTableHorizontalLine(sb, color, width, xOrigin, columnWidths, columnGap, y, skipColumns, artifact, TableGrid);

        private void DrawTableRowFill(StringBuilder sb, global::OfficeIMO.OfficeColor color, double xOrigin, double[] columnWidths, double columnGap, double y, double height, bool[] skipColumns, bool artifact = false) =>
            PdfWriter.DrawTableRowFill(sb, color, xOrigin, columnWidths, columnGap, y, height, skipColumns, artifact, Grid);

        private void DrawPlainRowBorders(StringBuilder sb, TableBlock table, global::OfficeIMO.OfficeColor color, double widthStroke, int rowIndex, int columns, IReadOnlyList<double> columnWidths, double columnGap, double x, double y, double width, double height, bool artifact) =>
            PdfWriter.DrawPlainRowBorders(sb, table, color, widthStroke, rowIndex, columns, columnWidths, columnGap, x, y, width, height, artifact, TableGrid);

        private void DrawRoundedRowRect(StringBuilder sb, global::OfficeIMO.OfficeColor color, double widthStroke, double x, double y, double w, double h, double radius, bool tl, bool tr, bool br, bool bl, bool artifact = false) =>
            PdfWriter.DrawRoundedRowRect(sb, color, widthStroke, x, y, w, h, radius, tl, tr, br, bl, artifact, Grid);
    }
}
