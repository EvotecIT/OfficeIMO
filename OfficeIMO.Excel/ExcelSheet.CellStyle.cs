using OfficeIMO.Excel.OpenXml;
using OfficeIMO.Excel.Utilities;
using OfficeIMO.OpenXml.Internal;

namespace OfficeIMO.Excel {
    public readonly partial struct ExcelCell {
        /// <summary>
        /// Gets a read-only snapshot of the cell's visual style.
        /// </summary>
        public ExcelCellStyleInfo GetStyle() => Sheet.GetCellStyle(Row, Column);
    }

    public partial class ExcelSheet {
        internal ExcelCellStyleInfo GetCellStyle(int row, int column) {
            var cell = TryGetExistingCell(row, column);
            if (cell == null) {
                return new ExcelCellStyleInfo();
            }

            return GetCellStyleByIndex(cell.StyleIndex?.Value ?? 0U);
        }

        /// <summary>Reads a cell's style, resolving its style index through a read-pass <paramref name="cache"/>.</summary>
        internal ExcelCellStyleInfo GetCellStyle(int row, int column, Dictionary<uint, ExcelCellStyleInfo> cache) {
            var cell = TryGetExistingCell(row, column);
            if (cell == null) {
                return new ExcelCellStyleInfo();
            }

            return GetCellStyleByIndex(cell.StyleIndex?.Value ?? 0U, cache);
        }

        /// <summary>
        /// Resolves a style index through <paramref name="cache"/>, so a read pass over many cells resolves each
        /// distinct index once. Entries are shared between cells and must not be modified; a cache is valid only
        /// while the workbook styles do not change, so callers keep it for one read pass.
        /// </summary>
        internal ExcelCellStyleInfo GetCellStyleByIndex(uint styleIndex, Dictionary<uint, ExcelCellStyleInfo> cache) {
            if (!cache.TryGetValue(styleIndex, out ExcelCellStyleInfo? style)) {
                style = GetCellStyleByIndex(styleIndex);
                cache.Add(styleIndex, style);
            }

            return style;
        }

        internal ExcelCellStyleInfo GetCellStyleByIndex(uint styleIndex) {
            ExcelPartRef workbook = ExcelPartRef.Workbook(_excelDocument);
            return GetCellStyleByIndex(styleIndex, workbook, ExcelDocument.ReadWorkbookStyles(workbook));
        }

        /// <summary>Reads the stylesheet once for a render pass while giving each cell its own mutable visual style.</summary>
        internal Func<int, int, ExcelCellStyleInfo> CaptureCellStyleReader() {
            ExcelPartRef workbook = ExcelPartRef.Workbook(_excelDocument);
            OfficeXmlNode stylesheet = ExcelDocument.ReadWorkbookStyles(workbook);
            return (row, column) => TryGetExistingCell(row, column) is { } cell
                ? GetCellStyleByIndex(cell.StyleIndex?.Value ?? 0U, workbook, stylesheet)
                : new ExcelCellStyleInfo();
        }

        private static ExcelCellStyleInfo GetCellStyleByIndex(uint styleIndex, ExcelPartRef workbook, OfficeXmlNode stylesheet) {
            if (stylesheet.IsNone) return new ExcelCellStyleInfo { StyleIndex = styleIndex };

            OfficeXmlNode format = StyleEntry(stylesheet, "cellXfs", "xf", styleIndex);
            uint fontId = format.UInt32Attribute("fontId") ?? 0U;
            OfficeXmlNode font = StyleEntry(stylesheet, "fonts", "font", fontId);
            OfficeXmlNode fill = StyleEntry(stylesheet, "fills", "fill", format.UInt32Attribute("fillId") ?? 0U);
            OfficeXmlNode border = StyleEntry(stylesheet, "borders", "border", format.UInt32Attribute("borderId") ?? 0U);
            OfficeXmlNode alignment = ExcelStylesheet.StyleCollection(format, "alignment");
            OfficeXmlNode palette = ExcelStylesheet.StyleCollection(ExcelStylesheet.StyleCollection(stylesheet, "colors"), "indexedColors");
            OfficeXmlNode? scheme = null;
            OfficeXmlNode ColorScheme() => scheme ??= ExcelThemeColorResolver.FindColorScheme(workbook.Theme.Root);
            string? ResolveColor(OfficeXmlNode color) => ExcelThemeColorResolver.Resolve(color, ColorScheme, palette);
            uint.TryParse(format.Attribute("numFmtId"), System.Globalization.NumberStyles.None,
                System.Globalization.CultureInfo.InvariantCulture, out uint numberFormatId);
            string? numberFormatCode = GetNumberFormatCode(stylesheet, numberFormatId);
            OfficeXmlNode underline = ExcelStylesheet.StyleCollection(font, "u");
            string? underlineToken = underline.Attribute("val");
            string? verticalText = ExcelStylesheet.StyleCollection(font, "vertAlign").Attribute("val");
            OfficeXmlNode pattern = ExcelStylesheet.StyleCollection(fill, "patternFill");
            string? patternType = pattern.Attribute("patternType");
            string? foreground = ResolveColor(ExcelStylesheet.StyleCollection(pattern, "fgColor"));
            string? background = ResolveColor(ExcelStylesheet.StyleCollection(pattern, "bgColor"));
            bool hasGradient = ExcelStylesheet.StyleCollection(fill, "gradientFill").Exists;
            bool hasSimpleGradient = ExcelGradientFillResolver.TryResolveSimpleLinearGradient(fill, ResolveColor, out ExcelGradientFillInfo gradient);

            return new ExcelCellStyleInfo {
                StyleIndex = styleIndex,
                NumberFormatId = numberFormatId,
                NumberFormatCode = numberFormatCode,
                IsDateLike = ExcelBuiltInNumberFormats.IsDate(numberFormatId) || ExcelNumberFormatClassifier.LooksLikeDateFormat(numberFormatCode),
                Bold = ExcelOpenXmlFontProperty.IsEnabled(ExcelStylesheet.StyleCollection(font, "b")),
                Italic = ExcelOpenXmlFontProperty.IsEnabled(ExcelStylesheet.StyleCollection(font, "i")),
                Underline = ExcelOpenXmlFontProperty.IsUnderlineEnabled(underline.Exists, underlineToken),
                UnderlineStyle = underline.Exists && ExcelOpenXmlValueTypeExtensions.TryParseOpenXmlValue(underlineToken ?? "single", out ExcelUnderlineStyle underlineStyle)
                    ? underlineStyle : null,
                Strikethrough = ExcelOpenXmlFontProperty.IsEnabled(ExcelStylesheet.StyleCollection(font, "strike")),
                VerticalTextAlignment = verticalText != null && ExcelOpenXmlValueTypeExtensions.TryParseOpenXmlValue(verticalText, out ExcelVerticalTextAlignment verticalStyle)
                    ? verticalStyle : null,
                FontName = ExcelStylesheet.StyleCollection(font, "name").Attribute("val"),
                IsFontFamilyExplicit = fontId != 0U,
                FontSize = ExcelStylesheet.StyleCollection(font, "sz").DoubleAttribute("val") is double fontSize ? OfficeLength.Points(fontSize) : null,
                FontColorArgb = ResolveColor(ExcelStylesheet.StyleCollection(font, "color")),
                FillColorArgb = patternType == "solid" ? foreground ?? background : background,
                FillPatternType = patternType == null ? (hasGradient ? "gradient" : null)
                    : patternType == "none" ? null : NormalizePatternType(patternType),
                FillPatternForegroundColorArgb = foreground,
                FillPatternBackgroundColorArgb = background,
                FillGradientUnsupported = hasGradient && !hasSimpleGradient,
                FillGradientStartColorArgb = hasSimpleGradient ? gradient.StartColorArgb : null,
                FillGradientEndColorArgb = hasSimpleGradient ? gradient.EndColorArgb : null,
                FillGradientStops = hasSimpleGradient ? CreateGradientStopSnapshots(gradient) : Array.Empty<ExcelGradientFillStopInspectionInfo>(),
                FillGradientDegree = hasSimpleGradient ? gradient.Degree : null,
                Border = BuildBorderSnapshot(border, ResolveColor),
                HorizontalAlignment = alignment.Attribute("horizontal"),
                VerticalAlignment = alignment.Attribute("vertical"),
                TextRotation = ToTextRotation(alignment.UInt32Attribute("textRotation")),
                TextIndent = alignment.UInt32Attribute("indent"),
                WrapText = alignment.BooleanAttribute("wrapText") == true,
                ShrinkToFit = alignment.BooleanAttribute("shrinkToFit") == true
            };
        }

        private static OfficeXmlNode StyleEntry(OfficeXmlNode stylesheet, string section, string name, uint index) {
            foreach (OfficeXmlNode entry in ExcelStylesheet.StyleChildren(ExcelStylesheet.StyleCollection(stylesheet, section), name)) {
                if (index == 0) return entry;
                index--;
            }
            return default;
        }

        private static IReadOnlyList<ExcelGradientFillStopInspectionInfo> CreateGradientStopSnapshots(ExcelGradientFillInfo gradient) =>
            gradient.Stops.Select(stop => new ExcelGradientFillStopInspectionInfo(stop.Offset, stop.ColorArgb)).ToArray();

        private static int? ToTextRotation(uint? value) {
            if (!value.HasValue) {
                return null;
            }

            return value.Value <= int.MaxValue ? (int)value.Value : (int?)null;
        }

        private static string NormalizePatternType(string? value) {
            string text = value ?? string.Empty;
            return string.IsNullOrEmpty(text) ? string.Empty : char.ToLowerInvariant(text[0]) + text.Substring(1);
        }

        private static ExcelCellBorderInfo? BuildBorderSnapshot(OfficeXmlNode border, Func<OfficeXmlNode, string?> resolveColor) {
            if (border.IsNone) return null;

            ExcelBorderSideInfo? Side(string name) {
                OfficeXmlNode side = ExcelStylesheet.StyleCollection(border, name);
                string? style = side.Attribute("style");
                string? color = resolveColor(ExcelStylesheet.StyleCollection(side, "color"));
                if (string.IsNullOrWhiteSpace(style) && string.IsNullOrWhiteSpace(color)) return null;
                return new ExcelBorderSideInfo {
                    Style = string.IsNullOrWhiteSpace(style) ? null : style!.Trim().ToLowerInvariant(),
                    ColorArgb = color
                };
            }

            ExcelBorderSideInfo? left = Side("left");
            ExcelBorderSideInfo? right = Side("right");
            ExcelBorderSideInfo? top = Side("top");
            ExcelBorderSideInfo? bottom = Side("bottom");
            ExcelBorderSideInfo? diagonal = Side("diagonal");
            bool diagonalUp = border.BooleanAttribute("diagonalUp") == true;
            bool diagonalDown = border.BooleanAttribute("diagonalDown") == true;
            if (left == null && right == null && top == null && bottom == null && (!diagonalUp && !diagonalDown || diagonal == null)) return null;

            return new ExcelCellBorderInfo {
                Left = left,
                Right = right,
                Top = top,
                Bottom = bottom,
                Diagonal = diagonal,
                DiagonalUp = diagonalUp,
                DiagonalDown = diagonalDown
            };
        }

        private static string? GetNumberFormatCode(OfficeXmlNode stylesheet, uint numberFormatId) {
            foreach (OfficeXmlNode format in ExcelStylesheet.StyleChildren(ExcelStylesheet.StyleCollection(stylesheet, "numFmts"), "numFmt")) {
                if (uint.TryParse(format.Attribute("numFmtId"), System.Globalization.NumberStyles.None,
                    System.Globalization.CultureInfo.InvariantCulture, out uint candidateId) && candidateId == numberFormatId) {
                    return format.Attribute("formatCode");
                }
            }

            return ExcelBuiltInNumberFormats.GetCode(numberFormatId);
        }

    }
}
