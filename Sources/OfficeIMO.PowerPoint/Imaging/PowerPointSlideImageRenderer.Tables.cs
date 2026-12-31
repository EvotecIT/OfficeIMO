using OfficeIMO.Drawing;
using OfficeIMO.OpenXml.Internal;

namespace OfficeIMO.PowerPoint {
    internal static partial class PowerPointSlideImageRenderer {
        private const int MaximumTableRasterRows = 4096;
        private const int MaximumTableRasterColumns = 4096;
        private const long MaximumTableRasterCells = 100_000L;

        /// <summary>Draws a table on its own. <paramref name="allowGaps"/> keeps a drawing that leaves out or cuts off some content.</summary>
        internal static bool TryCreateTableDrawing(PowerPointTable table, bool allowGaps,
            out OfficeDrawing drawing, out string? reason) {
            ArgumentNullException.ThrowIfNull(table);
            drawing = null!;
            if (!table.TryGetBoundsPoints(out double left, out double top,
                    out double width, out double height)
                || width <= 0D || height <= 0D) {
                reason = "The table has no positive renderable bounds.";
                return false;
            }
            if (!TryValidateTableRasterLimits(table, out reason)) {
                return false;
            }
            try {
                drawing = new OfficeDrawing(width, height);
                var diagnostics = new List<OfficeDiagnostic>();
                var mapping = new PowerPointShapeBoundsMapping(-left, -top,
                    1D, 1D);
                OfficeXmlNode colorScheme = table.OwnerSlide == null
                    ? default
                    : GetSlideColorScheme(table.OwnerSlide);
                // The picture takes the place of the table, so it keeps the size of its frame.
                AddTable(drawing, table, diagnostics, mapping, colorScheme, growRows: false);
                OfficeDiagnostic? failure = diagnostics
                    .FirstOrDefault(diagnostic => diagnostic.Severity
                        != OfficeDiagnosticSeverity.Information);
                if ((failure != null && !allowGaps) || drawing.Elements.Count == 0) {
                    reason = failure?.Message
                        ?? "The table renderer produced no visible drawing content.";
                    drawing = null!;
                    return false;
                }
                reason = null;
                return true;
            } catch (Exception exception) when (exception is ArgumentException
                                                or InvalidOperationException or OfficeLimitExceededException { Owner: OfficeLimitOwners.ImageExport or OfficeLimitOwners.ImageExportBatch }
                                                or OverflowException) {
                drawing = null!;
                reason = $"The table cannot be projected through the shared drawing renderer: {exception.Message}";
                return false;
            }
        }

        private static OfficeColor ResolveTableCellFillColor(PowerPointTable table, PowerPointTableCell cell, int row, int column, OfficeXmlNode tableStyle, OfficeXmlNode colorScheme, OfficeXmlNode colorMap) =>
            cell.NoFill ? OfficeColor.Transparent
                : OfficeXmlThemeColors.ResolveColor(cell.Element.Child(D, "tcPr").Child(D, "solidFill"), colorScheme, colorMap: colorMap)
                ?? ResolveTableStyleFillColor(table, row, column, tableStyle, colorScheme, colorMap)
                ?? OfficeColor.Transparent;

        internal static OfficeColor ResolveTableCellFillColorForExport(
            PowerPointTable table, PowerPointTableCell cell, int row, int column) =>
            ResolveTableCellFillColorForExport(table, cell, row, column, ResolveTableStyleElement(table));

        internal static OfficeColor ResolveTableCellFillColorForExport(
            PowerPointTable table, PowerPointTableCell cell, int row, int column, OfficeXmlNode tableStyle) {
            OfficeXmlNode colorScheme = ResolveTableColorScheme(table);
            return ResolveTableCellFillColor(table,
                cell, row, column,
                tableStyle, colorScheme, ResolveTableColorMap(table));
        }

        /// <summary>The fill of a cell or its table style, the first color of a gradient, or null when neither fills it.</summary>
        internal static OfficeColor? FindTableCellFillColorForExport(PowerPointTable table, PowerPointTableCell cell, int row, int column, OfficeXmlNode tableStyle) {
            if (cell.NoFill) return OfficeColor.Transparent;
            OfficeXmlNode colorScheme = ResolveTableColorScheme(table), colorMap = ResolveTableColorMap(table), properties = cell.Element.Child(D, "tcPr");
            return OfficeXmlThemeColors.ResolveColor(properties.Child(D, "solidFill"), colorScheme, colorMap: colorMap)
                ?? OfficeXmlThemeColors.ResolveColor(properties.Child(D, "gradFill").Child(D, "gsLst").Child(D, "gs"), colorScheme, colorMap: colorMap)
                ?? ResolveTableStyleFillColor(table, row, column, tableStyle, colorScheme, colorMap);
        }

        /// <summary>The color that a run of a cell has itself or gets from the table style.</summary>
        internal static OfficeColor? FindTableCellTextColorForExport(PowerPointTable table, PowerPointTextRun run, int row, int column, OfficeXmlNode tableStyle) {
            OfficeXmlNode colorScheme = ResolveTableColorScheme(table), colorMap = ResolveTableColorMap(table);
            OfficeColor? color = run.PropertiesElement is { Exists: true } properties ? OfficeXmlThemeColors.ResolveColor(properties.Child(D, "solidFill"), colorScheme, colorMap: colorMap) : null;
            foreach (OfficeXmlNode style in ResolveTableCellTextStyleElements(table, row, column, tableStyle)) color ??= OfficeXmlThemeColors.ResolveColor(style, colorScheme, colorMap: colorMap);
            return color;
        }

        internal static OfficeBorderBox ResolveTableCellBordersForExport(
            PowerPointTable table, PowerPointTableCell cell, int row, int column) =>
            ResolveTableCellBordersForExport(table, cell, row, column, ResolveTableStyleElement(table));

        internal static OfficeBorderBox ResolveTableCellBordersForExport(
            PowerPointTable table, PowerPointTableCell cell, int row, int column, OfficeXmlNode tableStyle) {
            OfficeXmlNode colorScheme = ResolveTableColorScheme(table);
            (int rowSpan, int columnSpan) = cell.Merge;
            return ResolveTableCellBorders(table,
                cell, row, column, Math.Max(1, rowSpan), Math.Max(1, columnSpan),
                tableStyle, colorScheme, ResolveTableColorMap(table));
        }

        internal static OfficeColor ResolveTableCellFillColorForBinary(
            PowerPointTable table, int row, int column) =>
            ResolveTableCellFillColorForExport(table, table.GetCell(row, column), row, column);

        /// <summary>The color of a color element of a table, in the colors of the slide the table is on.</summary>
        internal static OfficeColor? ResolveTableColorForBinary(PowerPointTable table, OfficeXmlNode color) =>
            OfficeXmlThemeColors.ResolveColor(color, ResolveTableColorScheme(table), colorMap: ResolveTableColorMap(table));

        internal static OfficeColor? ResolveTableStyleTextColorForBinary(PowerPointTable table, OfficeXmlNode style) =>
            ResolveTableStyleTextColor(style, ResolveTableColorScheme(table), ResolveTableColorMap(table));

        /// <summary>The text color a part of a table style states itself, or else in its font reference.</summary>
        private static OfficeColor? ResolveTableStyleTextColor(OfficeXmlNode style, OfficeXmlNode colorScheme, OfficeXmlNode colorMap) =>
            OfficeXmlThemeColors.ResolveColor(style, colorScheme, colorMap: colorMap)
            ?? OfficeXmlThemeColors.ResolveColor(style.Child(D, "fontRef"), colorScheme, colorMap: colorMap);

        internal static OfficeBorderBox ResolveTableCellBordersForBinary(
            PowerPointTable table, int row, int column) =>
            ResolveTableCellBordersForExport(table, table.GetCell(row, column), row, column);

        private static OfficeBorderBox ResolveTableCellBorders(PowerPointTable table, PowerPointTableCell cell, int row, int column, int rowSpan, int columnSpan, OfficeXmlNode tableStyle, OfficeXmlNode colorScheme, OfficeXmlNode colorMap) {
            OfficeXmlNode properties = cell.Element.Child(D, "tcPr");
            return new OfficeBorderBox(
                ResolveTableCellBorderSide(properties.Child(D, "lnL"), colorScheme, colorMap, ResolveTableStyleBorderSide(table, row, column, rowSpan, columnSpan, tableStyle, TableCellBorderEdge.Left, colorScheme, colorMap)),
                ResolveTableCellBorderSide(properties.Child(D, "lnT"), colorScheme, colorMap, ResolveTableStyleBorderSide(table, row, column, rowSpan, columnSpan, tableStyle, TableCellBorderEdge.Top, colorScheme, colorMap)),
                ResolveTableCellBorderSide(properties.Child(D, "lnR"), colorScheme, colorMap, ResolveTableStyleBorderSide(table, row, column, rowSpan, columnSpan, tableStyle, TableCellBorderEdge.Right, colorScheme, colorMap)),
                ResolveTableCellBorderSide(properties.Child(D, "lnB"), colorScheme, colorMap, ResolveTableStyleBorderSide(table, row, column, rowSpan, columnSpan, tableStyle, TableCellBorderEdge.Bottom, colorScheme, colorMap)),
                ResolveOptionalTableCellBorderSide(properties.Child(D, "lnTlToBr"), colorScheme, colorMap),
                ResolveOptionalTableCellBorderSide(properties.Child(D, "lnBlToTr"), colorScheme, colorMap));
        }

        private static OfficeBorderSide ResolveTableCellBorderSide(OfficeXmlNode line, OfficeXmlNode colorScheme, OfficeXmlNode colorMap, OfficeBorderSide? fallback = null) {
            if (line.IsNone) {
                return fallback ?? new OfficeBorderSide(OfficeColor.FromRgb(191, 191, 191), OfficeLength.Points(0.5D));
            }

            if (!line.Child(D, "noFill").IsNone) {
                return new OfficeBorderSide(OfficeColor.FromRgba(0, 0, 0, 0), OfficeLength.Points(0D));
            }

            int? lineWidth = line.Int32Attribute("w");
            double width = lineWidth > 0
                ? lineWidth.Value / 12700D
                : 0.75D;
            OfficeColor color = OfficeXmlThemeColors.ResolveColor(line.Child(D, "solidFill"), colorScheme, colorMap: colorMap)
                ?? OfficeColor.FromRgb(191, 191, 191);
            string? dash = line.Child(D, "prstDash").Attribute("val");
            // DrawingML's double-line width includes both strokes and the intervening gap.
            if (line.Attribute("cmpd") == "dbl") {
                return new OfficeBorderSide(color, OfficeLength.Points(width / 3D), MapDash(dash),
                    OfficeBorderLineKind.Double, OfficeLength.Points(2D * width / 3D));
            }
            return new OfficeBorderSide(color, OfficeLength.Points(width), MapDash(dash));
        }

        private static OfficeBorderSide? ResolveOptionalTableCellBorderSide(OfficeXmlNode line, OfficeXmlNode colorScheme, OfficeXmlNode colorMap) =>
            line.IsNone ? null : ResolveTableCellBorderSide(line, colorScheme, colorMap);

    }
}
