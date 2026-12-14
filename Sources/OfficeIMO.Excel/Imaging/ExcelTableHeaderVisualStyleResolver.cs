namespace OfficeIMO.Excel {
    internal readonly struct ExcelTableHeaderVisualStyle {
        internal ExcelTableHeaderVisualStyle(string? fillColorArgb, string fontColorArgb, bool bold, string? borderColorArgb) {
            FillColorArgb = fillColorArgb;
            FontColorArgb = fontColorArgb;
            Bold = bold;
            BorderColorArgb = borderColorArgb;
        }

        internal string? FillColorArgb { get; }

        internal string FontColorArgb { get; }

        internal bool Bold { get; }

        internal string? BorderColorArgb { get; }
    }

    /// <summary>
    /// Projects built-in table header appearance into dependency-free image snapshots.
    /// Excel stores built-in table styles as table metadata rather than cell style indexes,
    /// so managed SVG/PNG rendering needs this narrow visual projection.
    /// </summary>
    internal static class ExcelTableHeaderVisualStyleResolver {
        internal static IReadOnlyDictionary<string, ExcelTableHeaderVisualStyle> Build(
            ExcelSheet sheet,
            int firstRow,
            int firstColumn,
            int lastRow,
            int lastColumn) {
            var styles = new Dictionary<string, ExcelTableHeaderVisualStyle>(StringComparer.OrdinalIgnoreCase);
            foreach (ExcelTableInfo table in sheet.GetTables()) {
                string reference = table.Range;
                if (string.IsNullOrWhiteSpace(reference)
                    || !table.HasHeaderRow
                    || !ExcelA1.TryParseRange(reference!, out int tableFirstRow, out int tableFirstColumn, out _, out int tableLastColumn)
                    || tableFirstRow < firstRow
                    || tableFirstRow > lastRow) {
                    continue;
                }

                if (!ExcelBuiltInTableStylePaletteResolver.TryCreate(
                        sheet.Document,
                        table.StyleName,
                        out ExcelBuiltInTableStylePalette? palette)) {
                    continue;
                }

                var visualStyle = new ExcelTableHeaderVisualStyle(
                    palette!.HeaderFill,
                    palette.HeaderText ?? "000000",
                    palette.HeaderBold,
                    palette.Border);

                int startColumn = Math.Max(firstColumn, tableFirstColumn);
                int endColumn = Math.Min(lastColumn, tableLastColumn);
                for (int column = startColumn; column <= endColumn; column++) {
                    styles[ExcelA1.CellReference(tableFirstRow, column)] = visualStyle;
                }
            }

            return styles;
        }

        internal static ExcelCellStyleInfo Apply(ExcelCellStyleInfo style, ExcelTableHeaderVisualStyle tableStyle) {
            bool hasDirectStyle = style.StyleIndex != 0U;
            bool preserveDirectFill = hasDirectStyle && HasDirectFill(style);
            bool useTableFill = !preserveDirectFill && !string.IsNullOrWhiteSpace(tableStyle.FillColorArgb);
            bool preserveDirectBorder = hasDirectStyle && style.Border != null;
            string? fillColorArgb = useTableFill ? tableStyle.FillColorArgb : style.FillColorArgb;
            string? fontColorArgb = style.OverridesTableFontColor
                ? style.FontColorArgb ?? "000000"
                : tableStyle.FontColorArgb;

            return new ExcelCellStyleInfo {
                StyleIndex = style.StyleIndex,
                NumberFormatId = style.NumberFormatId,
                NumberFormatCode = style.NumberFormatCode,
                IsDateLike = style.IsDateLike,
                Bold = style.Bold || tableStyle.Bold && !style.IsExplicitlyNotBold,
                IsExplicitlyNotBold = style.IsExplicitlyNotBold,
                Italic = style.Italic,
                Underline = style.Underline,
                UnderlineStyle = style.UnderlineStyle,
                Strikethrough = style.Strikethrough,
                VerticalTextAlignment = style.VerticalTextAlignment,
                FontName = style.FontName,
                IsFontFamilyExplicit = style.IsFontFamilyExplicit,
                OverridesTableFontColor = true,
                FontSize = style.FontSize,
                TextRotation = style.TextRotation,
                FontColorArgb = fontColorArgb,
                FillColorArgb = fillColorArgb,
                FillPatternType = useTableFill ? "solid" : style.FillPatternType,
                FillPatternForegroundColorArgb = useTableFill ? tableStyle.FillColorArgb : style.FillPatternForegroundColorArgb,
                FillPatternBackgroundColorArgb = useTableFill ? tableStyle.FillColorArgb : style.FillPatternBackgroundColorArgb,
                FillGradientUnsupported = !useTableFill && style.FillGradientUnsupported,
                FillGradientStartColorArgb = useTableFill ? null : style.FillGradientStartColorArgb,
                FillGradientEndColorArgb = useTableFill ? null : style.FillGradientEndColorArgb,
                FillGradientStops = useTableFill ? Array.Empty<ExcelGradientFillStopInspectionInfo>() : style.FillGradientStops,
                FillGradientDegree = useTableFill ? null : style.FillGradientDegree,
                Border = preserveDirectBorder ? style.Border : CreateTableBorder(tableStyle.BorderColorArgb),
                HorizontalAlignment = style.HorizontalAlignment,
                VerticalAlignment = style.VerticalAlignment,
                TextIndent = style.TextIndent,
                WrapText = style.WrapText,
                ShrinkToFit = style.ShrinkToFit
            };
        }

        private static bool HasDirectFill(ExcelCellStyleInfo style) =>
            !string.IsNullOrWhiteSpace(style.FillColorArgb) ||
            !string.IsNullOrWhiteSpace(style.FillPatternType) ||
            !string.IsNullOrWhiteSpace(style.FillPatternForegroundColorArgb) ||
            !string.IsNullOrWhiteSpace(style.FillPatternBackgroundColorArgb) ||
            style.FillGradientUnsupported ||
            !string.IsNullOrWhiteSpace(style.FillGradientStartColorArgb) ||
            !string.IsNullOrWhiteSpace(style.FillGradientEndColorArgb) ||
            style.FillGradientStops.Count > 0 ||
            style.FillGradientDegree.HasValue;

        private static ExcelCellBorderInfo? CreateTableBorder(string? colorArgb) {
            if (string.IsNullOrWhiteSpace(colorArgb)) {
                return null;
            }

            return new ExcelCellBorderInfo(
                left: new ExcelBorderSideInfo("thin", colorArgb),
                right: new ExcelBorderSideInfo("thin", colorArgb),
                top: new ExcelBorderSideInfo("thin", colorArgb),
                bottom: new ExcelBorderSideInfo("thin", colorArgb));
        }

    }
}
