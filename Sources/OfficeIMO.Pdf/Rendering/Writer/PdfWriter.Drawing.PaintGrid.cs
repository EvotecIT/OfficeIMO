namespace OfficeIMO.Pdf;

internal static partial class PdfWriter {
    /// <summary>The device grid of one page, which borders and shading share with the text.</summary>
    private readonly record struct PaintGrid(PdfTextPlacement Placement, double PageHeight) {
        internal static PaintGrid? For(PdfCreateOptions options) =>
            options.TextPlacement is { } placement ? new PaintGrid(placement, options.PageHeight.ToPoints()) : null;

        private double Snap(double position) => Placement.GetPosition(Math.Floor(position / Placement.Unit + 0.5D + 1E-6D));

        /// <summary>Moves a filled area's edges onto the grid.</summary>
        internal void Align(ref double x, ref double y, ref double width, ref double height) {
            double left = Snap(x), top = Snap(PageHeight - y - height);
            width = Snap(x + width) - left;
            height = Snap(PageHeight - y) - top;
            x = left;
            y = PageHeight - top - height;
        }

        /// <summary>Fills a solid straight line as a rectangle of whole steps, at least one step thick.</summary>
        internal void FillLine(StringBuilder sb, global::OfficeIMO.OfficeColor color, double strokeWidth, double x1, double y1, double x2, double y2) {
            double thickness = Placement.SnapLength(strokeWidth), left, top, width, height;
            if (y1 == y2) {
                left = Snap(Math.Min(x1, x2));
                width = Snap(Math.Max(x1, x2)) - left;
                top = Snap(PageHeight - y1 - strokeWidth / 2D);
                height = thickness;
            } else {
                left = Snap(x1 - strokeWidth / 2D);
                width = thickness;
                top = Snap(PageHeight - Math.Max(y1, y2));
                height = Snap(PageHeight - Math.Min(y1, y2)) - top;
            }
            new ContentStreamBuilder(sb)
                .SaveState()
                .FillColor(color)
                .Rectangle(left, PageHeight - top - height, width, height)
                .FillPath()
                .RestoreState();
        }

        /// <summary>Fills the outline of a rectangle as four such lines, whose ends meet in full corners.</summary>
        internal void FillFrame(StringBuilder sb, global::OfficeIMO.OfficeColor color, double strokeWidth, double x, double y, double width, double height) {
            double thickness = Placement.SnapLength(strokeWidth), half = strokeWidth / 2D;
            double left = Snap(x - half), right = Snap(x + width - half) + thickness;
            double top = PageHeight - Snap(PageHeight - y - height - half), bottom = PageHeight - Snap(PageHeight - y - half) - thickness;
            new ContentStreamBuilder(sb)
                .SaveState()
                .FillColor(color)
                .Rectangle(left, top - thickness, right - left, thickness).PathSeparator()
                .Rectangle(right - thickness, bottom, thickness, top - bottom).PathSeparator()
                .Rectangle(left, bottom, right - left, thickness).PathSeparator()
                .Rectangle(left, bottom, thickness, top - bottom)
                .FillPath()
                .RestoreState();
        }
    }

    private sealed partial class LayoutContext {
        // The page's grid goes with everything this context paints, so the shared drawing helpers stay free of page state.
        private PaintGrid? Grid => PaintGrid.For(currentOpts);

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
