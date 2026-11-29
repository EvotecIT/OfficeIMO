using DocumentFormat.OpenXml.Spreadsheet;
using DocumentFormat.OpenXml.Packaging;
using OfficeIMO.Excel.Utilities;
using OfficeIMO.Core.Internal.OpenXml;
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
            ExcelGridCell? cell = TryGetExistingCell(row, column);
            if (cell == null) {
                return new ExcelCellStyleInfo();
            }

            return GetCellStyleByIndex(cell.StyleIndex ?? 0U);
        }

        /// <summary>Reads a cell's style, resolving its style index through a read-pass <paramref name="cache"/>.</summary>
        internal ExcelCellStyleInfo GetCellStyle(int row, int column, Dictionary<uint, ExcelCellStyleInfo> cache) {
            ExcelGridCell? cell = TryGetExistingCell(row, column);
            if (cell == null) {
                return new ExcelCellStyleInfo();
            }

            return GetCellStyleByIndex(cell.StyleIndex ?? 0U, cache);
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
            WorkbookPart? workbookPart = _excelDocument.WorkbookPartRoot;
            Stylesheet? stylesheet = workbookPart?.WorkbookStylesPart?.Stylesheet;
            if (stylesheet == null) {
                return new ExcelCellStyleInfo {
                    StyleIndex = styleIndex
                };
            }

            // Only read here, so the stylesheet's own element serves without a copy.
            CellFormat format = FindCellFormat(stylesheet, styleIndex)
                ?? new CellFormat { NumberFormatId = 0U, FontId = 0U, FillId = 0U, BorderId = 0U, FormatId = 0U };
            Font? font = stylesheet.Fonts?.Elements<Font>().ElementAtOrDefault((int)(format.FontId?.Value ?? 0U));
            Fill? fill = stylesheet.Fills?.Elements<Fill>().ElementAtOrDefault((int)(format.FillId?.Value ?? 0U));
            Border? border = stylesheet.Borders?.Elements<Border>().ElementAtOrDefault((int)(format.BorderId?.Value ?? 0U));
            uint.TryParse(format.NumberFormatId?.InnerText, System.Globalization.NumberStyles.None,
                System.Globalization.CultureInfo.InvariantCulture, out uint numberFormatId);
            string? numberFormatCode = GetNumberFormatCode(OfficeXmlNode.FromSdk(stylesheet), numberFormatId);
            bool hasSimpleGradient = ExcelGradientFillResolver.TryResolveSimpleLinearGradient(fill, workbookPart, out ExcelGradientFillInfo gradient);

            return new ExcelCellStyleInfo {
                StyleIndex = styleIndex,
                NumberFormatId = numberFormatId,
                NumberFormatCode = numberFormatCode,
                IsDateLike = IsBuiltInDate(numberFormatId) || ExcelNumberFormatClassifier.LooksLikeDateFormat(numberFormatCode),
                Bold = ExcelOpenXmlFontProperty.IsEnabled(font?.Bold),
                Italic = ExcelOpenXmlFontProperty.IsEnabled(font?.Italic),
                Underline = ExcelOpenXmlFontProperty.IsUnderlineEnabled(font?.Underline),
                UnderlineStyle = font?.Underline == null
                    ? null
                    : (font.Underline.Val?.Value ?? UnderlineValues.Single).ToOfficeEnum(),
                Strikethrough = ExcelOpenXmlFontProperty.IsEnabled(font?.Strike),
                VerticalTextAlignment = font?.VerticalTextAlignment?.Val?.Value.ToOfficeEnum(),
                FontName = font?.FontName?.Val?.Value,
                IsFontFamilyExplicit = (format.FontId?.Value ?? 0U) != 0U,
                FontSize = font?.FontSize?.Val?.Value is double fontSize ? OfficeLength.Points(fontSize) : null,
                FontColorArgb = ExcelThemeColorResolver.Resolve(font?.Color, workbookPart),
                FillColorArgb = GetFillArgb(fill, workbookPart),
                FillPatternType = GetFillPatternType(fill),
                FillPatternForegroundColorArgb = GetFillPatternForegroundArgb(fill, workbookPart),
                FillPatternBackgroundColorArgb = GetFillPatternBackgroundArgb(fill, workbookPart),
                FillGradientUnsupported = fill?.GradientFill != null && !hasSimpleGradient,
                FillGradientStartColorArgb = hasSimpleGradient ? gradient.StartColorArgb : null,
                FillGradientEndColorArgb = hasSimpleGradient ? gradient.EndColorArgb : null,
                FillGradientStops = hasSimpleGradient ? CreateGradientStopSnapshots(gradient) : Array.Empty<ExcelGradientFillStopInspectionInfo>(),
                FillGradientDegree = hasSimpleGradient ? gradient.Degree : null,
                Border = BuildBorderSnapshot(border, workbookPart),
                HorizontalAlignment = format.Alignment?.Horizontal?.InnerText,
                VerticalAlignment = format.Alignment?.Vertical?.InnerText,
                TextRotation = ToTextRotation(format.Alignment?.TextRotation?.Value),
                TextIndent = format.Alignment?.Indent?.Value,
                WrapText = format.Alignment?.WrapText?.Value == true,
                ShrinkToFit = format.Alignment?.ShrinkToFit?.Value == true
            };
        }

        private static IReadOnlyList<ExcelGradientFillStopInspectionInfo> CreateGradientStopSnapshots(ExcelGradientFillInfo gradient) =>
            gradient.Stops.Select(stop => new ExcelGradientFillStopInspectionInfo(stop.Offset, stop.ColorArgb)).ToArray();

        private static int? ToTextRotation(uint? value) {
            if (!value.HasValue) {
                return null;
            }

            return value.Value <= int.MaxValue ? (int)value.Value : (int?)null;
        }

        private static string? GetFillArgb(Fill? fill, WorkbookPart? workbookPart) {
            PatternFill? pattern = fill?.PatternFill;
            if (pattern == null) {
                return null;
            }

            if (pattern.PatternType?.Value == PatternValues.Solid) {
                return ExcelThemeColorResolver.Resolve(pattern.ForegroundColor, workbookPart)
                    ?? ExcelThemeColorResolver.Resolve(pattern.BackgroundColor, workbookPart);
            }

            return ExcelThemeColorResolver.Resolve(pattern.BackgroundColor, workbookPart);
        }

        private static string? GetFillPatternType(Fill? fill) {
            PatternFill? pattern = fill?.PatternFill;
            if (pattern?.PatternType?.Value == null) {
                return fill?.GradientFill != null ? "gradient" : null;
            }

            if (pattern.PatternType.Value == PatternValues.None) {
                return null;
            }

            return NormalizePatternType(pattern.PatternType.InnerText);
        }

        private static string? GetFillPatternForegroundArgb(Fill? fill, WorkbookPart? workbookPart) {
            PatternFill? pattern = fill?.PatternFill;
            return pattern == null ? null : ExcelThemeColorResolver.Resolve(pattern.ForegroundColor, workbookPart);
        }

        private static string? GetFillPatternBackgroundArgb(Fill? fill, WorkbookPart? workbookPart) {
            PatternFill? pattern = fill?.PatternFill;
            return pattern == null ? null : ExcelThemeColorResolver.Resolve(pattern.BackgroundColor, workbookPart);
        }

        private static string NormalizePatternType(string? value) {
            string text = value ?? string.Empty;
            return string.IsNullOrEmpty(text) ? string.Empty : char.ToLowerInvariant(text[0]) + text.Substring(1);
        }

        private static ExcelCellBorderInfo? BuildBorderSnapshot(Border? border, WorkbookPart? workbookPart) {
            if (border == null) {
                return null;
            }

            ExcelBorderSideInfo? left = BuildBorderSideSnapshot(border.LeftBorder, workbookPart);
            ExcelBorderSideInfo? right = BuildBorderSideSnapshot(border.RightBorder, workbookPart);
            ExcelBorderSideInfo? top = BuildBorderSideSnapshot(border.TopBorder, workbookPart);
            ExcelBorderSideInfo? bottom = BuildBorderSideSnapshot(border.BottomBorder, workbookPart);
            ExcelBorderSideInfo? diagonal = BuildBorderSideSnapshot(border.DiagonalBorder, workbookPart);
            bool diagonalUp = border.DiagonalUp?.Value == true;
            bool diagonalDown = border.DiagonalDown?.Value == true;
            if (left == null && right == null && top == null && bottom == null && (!diagonalUp && !diagonalDown || diagonal == null)) {
                return null;
            }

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

        private static ExcelBorderSideInfo? BuildBorderSideSnapshot(BorderPropertiesType? borderSide, WorkbookPart? workbookPart) {
            if (borderSide == null) {
                return null;
            }

            string? style = ExtractBorderStyle(borderSide);
            string? colorArgb = ExcelThemeColorResolver.Resolve(borderSide.GetFirstChild<Color>(), workbookPart);
            if (string.IsNullOrWhiteSpace(style) && string.IsNullOrWhiteSpace(colorArgb)) {
                return null;
            }

            return new ExcelBorderSideInfo {
                Style = style,
                ColorArgb = colorArgb
            };
        }

        private static string? ExtractBorderStyle(BorderPropertiesType borderSide) {
            string xml = borderSide.OuterXml;
            if (string.IsNullOrWhiteSpace(xml)) {
                return null;
            }

            const string marker = "style=\"";
            int index = xml.IndexOf(marker, StringComparison.OrdinalIgnoreCase);
            if (index < 0) {
                return null;
            }

            index += marker.Length;
            int endIndex = xml.IndexOf('"', index);
            if (endIndex <= index) {
                return null;
            }

            string value = xml.Substring(index, endIndex - index);
            return string.IsNullOrWhiteSpace(value) ? null : value.Trim().ToLowerInvariant();
        }

        private static string? GetNumberFormatCode(OfficeXmlNode stylesheet, uint numberFormatId) {
            const int spreadsheet = OfficeXmlNamespaces.SpreadsheetML;
            foreach (OfficeXmlNode format in stylesheet.Child(spreadsheet, "numFmts").Children(spreadsheet, "numFmt")) {
                if (uint.TryParse(format.Attribute("numFmtId"), System.Globalization.NumberStyles.None,
                    System.Globalization.CultureInfo.InvariantCulture, out uint candidateId) && candidateId == numberFormatId) {
                    return format.Attribute("formatCode");
                }
            }

            return ExcelBuiltInNumberFormats.GetCode(numberFormatId);
        }

        private static bool IsBuiltInDate(uint numberFormatId) =>
            ExcelBuiltInNumberFormats.IsDate(numberFormatId);

    }
}
