using System.Globalization;
using System.Text;
using OfficeIMO.Drawing;
using OfficeIMO.OpenXml.Internal;

namespace OfficeIMO.PowerPoint;

internal static partial class PowerPointSlideImageRenderer {
    private static void AddTable(OfficeDrawing drawing, PowerPointTable table, List<OfficeDiagnostic> diagnostics, PowerPointShapeBoundsMapping mapping, OfficeXmlNode colorScheme, bool growRows = true) {
        if (!TryValidateTableRasterLimits(table, out string? limitReason)) {
            AddUnsupportedShapeDiagnostic(diagnostics, table,
                limitReason!);
            return;
        }
        if (!TryGetBounds(table, drawing, diagnostics, mapping, out double left, out double top, out double width, out double height)) {
            return;
        }

        if (table.RowCount == 0 || table.ColumnCount == 0) {
            AddUnsupportedShapeDiagnostic(diagnostics, table, "Skipped an empty PowerPoint table.");
            return;
        }

        double[] columnWidths = CreateTableColumnWidths(table, width);
        double[] rowHeights = CreateTableRowHeights(table, height);
        double[] columnLefts = CreateOffsets(columnWidths);
        OfficeXmlNode tableStyle = ResolveTableStyleElement(table);
        OfficeDrawing? grown = null;
        if (growRows && GrowRowsToText(table, columnWidths, rowHeights, tableStyle, mapping, colorScheme, OfficeDrawingTextLayout.CreateMetrics(drawing).MeasureText)) {
            height = rowHeights.Sum();
            if (top + height > drawing.Height) {
                // Rows that no longer fit on the slide run over its lower edge.
                grown = drawing;
                drawing = new OfficeDrawing(grown.Width, top + height + 1D) { TextShapingProvider = grown.TextShapingProvider, TextShapingLanguage = grown.TextShapingLanguage };
                drawing.Fonts.AddRange(grown.Fonts);
            }
        }
        double[] rowTops = CreateOffsets(rowHeights);

        foreach ((int row, int column, PowerPointTableCell cell) in table.EnumerateAnchorCells()) {
            (int rowSpan, int columnSpan) = cell.Merge;
            double cellLeft = left + columnLefts[column];
            double cellTop = top + rowTops[row];
            double cellWidth = SumSpan(columnWidths, column, columnSpan);
            double cellHeight = SumSpan(rowHeights, row, rowSpan);
            if (cellWidth <= 0D || cellHeight <= 0D) {
                continue;
            }

            AddTableCellShape(drawing, table, cell, row, column, rowSpan, columnSpan, tableStyle, cellLeft, cellTop, cellWidth, cellHeight, left, top, width, height, colorScheme);
            AddTableCellText(drawing, table, cell, ResolveTableCellTextStyleElements(table, row, column, tableStyle), cellLeft, cellTop, cellWidth, cellHeight, left, top, width, height, diagnostics, mapping, colorScheme);
        }
        grown?.AddDrawingForClippedRendering(drawing, 0D, 0D, null);
    }

    /// <summary>
    /// Makes rows as high as their text, as PowerPoint does when it shows a table: the stored height is only the least one.
    /// Text over several rows makes the last of them higher, when the rows are still too low with their own text.
    /// </summary>
    private static bool GrowRowsToText(PowerPointTable table, double[] columnWidths, double[] rowHeights, OfficeXmlNode tableStyle,
        PowerPointShapeBoundsMapping mapping, OfficeXmlNode colorScheme, Func<string?, double, string?, OfficeFontStyle, double> measure) {
        bool changed = false;
        foreach ((int row, int column, PowerPointTableCell cell) in table.EnumerateAnchorCells().OrderBy(anchor => anchor.Cell.RowSpan)) {
            (int rowSpan, int columnSpan) = cell.Merge;
            double missing = MeasureTableCellHeight(cell, ResolveTableCellTextStyleElements(table, row, column, tableStyle),
                SumSpan(columnWidths, column, columnSpan), mapping, colorScheme, measure) - SumSpan(rowHeights, row, rowSpan);
            if (missing <= 0.01D) continue;
            rowHeights[Math.Min(rowHeights.Length, row + Math.Max(1, rowSpan)) - 1] += missing;
            changed = true;
        }
        return changed;
    }

    /// <summary>The height in points that PowerPoint shows a table with, once its rows have grown to their text.</summary>
    internal static double MeasureShownTableHeight(PowerPointTable table) {
        double[] rowHeights = CreateTableRowHeights(table, table.Height.ToPoints());
        GrowForFitting(table, rowHeights, table.Width.ToPoints());
        return rowHeights.Sum();
    }

    /// <summary>How much higher, in points, PowerPoint shows each row of a table than its stored height.</summary>
    internal static double[] MeasureTableRowGrowth(PowerPointTable table, double width, double height) {
        double[] stored = CreateTableRowHeights(table, height), shown = (double[])stored.Clone();
        GrowForFitting(table, shown, width);
        return shown.Select((grown, row) => grown - stored[row]).ToArray();
    }

    private static void GrowForFitting(PowerPointTable table, double[] rowHeights, double width) {
        OfficeXmlNode colors = table.OwnerSlide == null ? default : GetSlideColorScheme(table.OwnerSlide);
        GrowRowsToText(table, CreateTableColumnWidths(table, width), rowHeights, ResolveTableStyleElement(table),
            PowerPointShapeBoundsMapping.Identity, colors, MeasureForFitting);
    }

    private static bool TryValidateTableRasterLimits(
        PowerPointTable table, out string? reason) {
        long cellCount = checked((long)table.RowCount * table.ColumnCount);
        if (table.RowCount > MaximumTableRasterRows
            || table.ColumnCount > MaximumTableRasterColumns
            || cellCount > MaximumTableRasterCells) {
            reason = $"The table rasterization request ({table.RowCount} rows, {table.ColumnCount} columns, {cellCount} cells) exceeds the safe limit of {MaximumTableRasterRows} rows, {MaximumTableRasterColumns} columns, or {MaximumTableRasterCells} cells.";
            return false;
        }
        reason = null;
        return true;
    }

    private static void AddTableCellShape(
        OfficeDrawing drawing,
        PowerPointTable table,
        PowerPointTableCell cell,
        int row,
        int column,
        int rowSpan,
        int columnSpan,
        OfficeXmlNode tableStyle,
        double cellLeft,
        double cellTop,
        double cellWidth,
        double cellHeight,
        double tableLeft,
        double tableTop,
        double tableWidth,
        double tableHeight,
        OfficeXmlNode colorScheme) {
        OfficeXmlNode colorMap = ResolveTableColorMap(table);
        OfficeColor fillColor = ResolveTableCellFillColor(table, cell, row, column, tableStyle, colorScheme, colorMap);

        OfficeTransform? transform = CreateTableCellTransform(table, cellLeft, cellTop, tableLeft, tableTop, tableWidth, tableHeight);
        drawing.AddBorderBox(cellLeft, cellTop, cellWidth, cellHeight, fillColor, ResolveTableCellBorders(table, cell, row, column, rowSpan, columnSpan, tableStyle, colorScheme, colorMap), transform);
    }

    private static double[] CreateTableColumnWidths(PowerPointTable table, double tableWidth) {
        double[] widths = new double[table.ColumnCount];
        double fallback = table.ColumnCount > 0 ? tableWidth / table.ColumnCount : tableWidth;
        for (int column = 0; column < widths.Length; column++) {
            double width = (table.GetColumnWidth(column)).ToPoints();
            widths[column] = width > 0D ? width : fallback;
        }

        NormalizeTableSegments(widths, tableWidth);
        return widths;
    }

    private static double[] CreateTableRowHeights(PowerPointTable table, double tableHeight) {
        double[] heights = new double[table.RowCount];
        double fallback = table.RowCount > 0 ? tableHeight / table.RowCount : tableHeight;
        for (int row = 0; row < heights.Length; row++) {
            double height = (table.GetRowHeight(row)).ToPoints();
            heights[row] = height > 0D ? height : fallback;
        }

        NormalizeTableSegments(heights, tableHeight);
        return heights;
    }

    private static void NormalizeTableSegments(double[] values, double targetTotal) {
        double currentTotal = 0D;
        for (int i = 0; i < values.Length; i++) {
            currentTotal += values[i];
        }

        if (currentTotal <= 0D) {
            double fallback = values.Length > 0 ? targetTotal / values.Length : targetTotal;
            for (int i = 0; i < values.Length; i++) {
                values[i] = fallback;
            }

            return;
        }

        double ratio = targetTotal / currentTotal;
        for (int i = 0; i < values.Length; i++) {
            values[i] *= ratio;
        }
    }

    private static double[] CreateOffsets(double[] values) {
        double[] offsets = new double[values.Length];
        double current = 0D;
        for (int i = 0; i < values.Length; i++) {
            offsets[i] = current;
            current += values[i];
        }

        return offsets;
    }

    private static double SumSpan(double[] values, int start, int span) {
        int count = Math.Max(1, span);
        int end = Math.Min(values.Length, start + count);
        double total = 0D;
        for (int i = start; i < end; i++) {
            total += values[i];
        }

        return total;
    }

    private static OfficeTransform? CreateTableCellTransform(
        PowerPointTable table,
        double cellLeft,
        double cellTop,
        double tableLeft,
        double tableTop,
        double tableWidth,
        double tableHeight) {
        double rotation = table.Rotation ?? 0D;
        bool flipHorizontal = table.HorizontalFlip == true;
        bool flipVertical = table.VerticalFlip == true;
        if (Math.Abs(rotation) < 0.000001D && !flipHorizontal && !flipVertical) {
            return null;
        }

        var transform = new OfficeImageFrameTransform(
            rotation,
            tableLeft + (tableWidth / 2D) - cellLeft,
            tableTop + (tableHeight / 2D) - cellTop,
            flipHorizontal,
            flipVertical);
        return transform.CreateDestinationTransform();
    }
}
