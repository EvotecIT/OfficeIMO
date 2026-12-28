using OfficeIMO.Drawing;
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
            using Locking.ReadScope read = EnterCellReadLock();
            if (!TryGetExistingCellStyleIndex(row, column, out uint styleIndex)) {
                return new ExcelCellStyleInfo();
            }

            return GetCellStyleByIndex(styleIndex);
        }

        /// <summary>Reads a cell's style, resolving its style index through a read-pass <paramref name="cache"/>.</summary>
        internal ExcelCellStyleInfo GetCellStyle(int row, int column, Dictionary<uint, ExcelCellStyleInfo> cache) {
            using Locking.ReadScope read = EnterCellReadLock();
            if (!TryGetExistingCellStyleIndex(row, column, out uint styleIndex)) {
                return new ExcelCellStyleInfo();
            }

            return GetCellStyleByIndex(styleIndex, cache);
        }

        /// <summary>
        /// Reads the style index of an existing cell. A compact cell is read where it is: turning it into markup would
        /// leave the row slower to search and larger after a read.
        /// </summary>
        private bool TryGetExistingCellStyleIndex(int row, int column, out uint styleIndex) {
            ExcelGridCell? cell = ProbeCell(row, column, out ExcelGridRow? storedRow, out ExcelStoredCell stored);
            if (storedRow != null) {
                styleIndex = stored.HasStyle ? stored.Style : 0U;
                return true;
            }

            styleIndex = cell?.StyleIndex ?? 0U;
            return cell != null;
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
            return ReadCellStyleSnapshot(styleIndex, workbook, ExcelDocument.ReadWorkbookStyles(workbook));
        }

        /// <summary>
        /// Reads the stylesheet once for a render pass while giving each cell its own mutable visual style. With
        /// <paramref name="shared"/> cells of one style get the same object, which must then stay as it is.
        /// </summary>
        internal Func<int, int, ExcelCellStyleInfo> CaptureCellStyleReader(bool shared = false) {
            ExcelPartRef workbook = ExcelPartRef.Workbook(_excelDocument);
            OfficeXmlNode stylesheet = ExcelDocument.ReadWorkbookStyles(workbook);
            var known = shared ? new Dictionary<uint, ExcelCellStyleInfo>() : null;
            var plain = new ExcelCellStyleInfo();
            return (row, column) => {
                if (!TryGetExistingCellStyleIndex(row, column, out uint styleIndex)) {
                    return shared ? plain : new ExcelCellStyleInfo();
                }
                if (known == null) return ReadCellStyleSnapshot(styleIndex, workbook, stylesheet);
                if (!known.TryGetValue(styleIndex, out ExcelCellStyleInfo? style)) {
                    known.Add(styleIndex, style = ReadCellStyleSnapshot(styleIndex, workbook, stylesheet));
                }
                return style;
            };
        }

        internal static ExcelCellStyleInfo ReadCellStyleSnapshot(uint styleIndex, ExcelPartRef workbook, OfficeXmlNode stylesheet) {
            if (stylesheet.IsNone) return new ExcelCellStyleInfo { StyleIndex = styleIndex };

            OfficeXmlNode format = ExcelStylesheet.StyleEntry(stylesheet, "cellXfs", "xf", styleIndex);
            uint fontId = format.UInt32Attribute("fontId") ?? 0U;
            OfficeXmlNode font = ExcelStylesheet.StyleEntry(stylesheet, "fonts", "font", fontId);
            OfficeXmlNode fill = ExcelStylesheet.StyleEntry(stylesheet, "fills", "fill", format.UInt32Attribute("fillId") ?? 0U);
            OfficeXmlNode border = ExcelStylesheet.StyleEntry(stylesheet, "borders", "border", format.UInt32Attribute("borderId") ?? 0U);
            return ReadCellStyleSnapshot(styleIndex, workbook, stylesheet, format, font, fill, border);
        }

        internal static ExcelCellStyleInfo ReadCellStyleSnapshot(uint styleIndex, ExcelPartRef workbook, OfficeXmlNode stylesheet,
            OfficeXmlNode format, OfficeXmlNode font, OfficeXmlNode fill, OfficeXmlNode border,
            IReadOnlyDictionary<uint, string>? numberFormats = null) {
            uint fontId = format.UInt32Attribute("fontId") ?? 0U;
            OfficeXmlNode alignment = ExcelStylesheet.StyleCollection(format, "alignment");
            OfficeXmlNode protection = ExcelStylesheet.StyleCollection(format, "protection");
            OfficeXmlNode palette = ExcelStylesheet.StyleCollection(ExcelStylesheet.StyleCollection(stylesheet, "colors"), "indexedColors");
            OfficeXmlNode? scheme = null;
            OfficeXmlNode ColorScheme() => scheme ??= ExcelThemeColorResolver.FindColorScheme(workbook.Theme.Root);
            string? ResolveColor(OfficeXmlNode color) => ExcelThemeColorResolver.Resolve(color, ColorScheme, palette);
            uint numberFormatId = format.UInt32Attribute("numFmtId") ?? 0U;
            string? numberFormatCode = numberFormats == null
                ? ExcelStylesheet.NumberFormatCode(stylesheet, numberFormatId)
                : numberFormats.TryGetValue(numberFormatId, out string? custom) ? custom : null;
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
                IsExplicitlyNotBold = ExcelStylesheet.StyleCollection(font, "b") is { Exists: true } regular && !ExcelOpenXmlFontProperty.IsEnabled(regular),
                Italic = ExcelOpenXmlFontProperty.IsEnabled(ExcelStylesheet.StyleCollection(font, "i")),
                Underline = ExcelOpenXmlFontProperty.IsUnderlineEnabled(underline.Exists, underlineToken),
                UnderlineStyle = underline.Exists && ExcelTextFormattingTokens.TryParseOpenXmlValue(underlineToken ?? "single", out OfficeTextDecorationStyle underlineStyle)
                    ? underlineStyle : null,
                Strikethrough = ExcelOpenXmlFontProperty.IsEnabled(ExcelStylesheet.StyleCollection(font, "strike")),
                Baseline = verticalText != null && ExcelTextFormattingTokens.TryParseOpenXmlValue(verticalText, out OfficeTextBaseline verticalStyle)
                    ? verticalStyle : null,
                FontFamily = ExcelStylesheet.StyleCollection(font, "name").Attribute("val"),
                IsFontFamilyExplicit = fontId != 0U && ExcelStylesheet.StyleCollection(font, "name").Exists,
                OverridesTableFontColor = fontId != 0U && !HasSameFontColor(font, ExcelStylesheet.StyleEntry(stylesheet, "fonts", "font", 0U)),
                FontSize = ExcelStylesheet.StyleCollection(font, "sz").DoubleAttribute("val") is double fontSize ? OfficeLength.Points(fontSize) : null,
                FontColorArgb = ResolveColor(ExcelStylesheet.StyleCollection(font, "color")),
                FillColorArgb = patternType == "solid" ? foreground ?? background : background,
                FillPatternToken = patternType == null ? (hasGradient ? "gradient" : null)
                    : patternType == "none" ? null : NormalizePatternType(patternType),
                FillPatternForegroundColorArgb = foreground,
                FillPatternBackgroundColorArgb = background,
                FillGradientUnsupported = hasGradient && !hasSimpleGradient,
                FillGradientStartColorArgb = hasSimpleGradient ? gradient.StartColorArgb : null,
                FillGradientEndColorArgb = hasSimpleGradient ? gradient.EndColorArgb : null,
                FillGradientStops = hasSimpleGradient ? CreateGradientStopSnapshots(gradient) : Array.Empty<OfficeGradientStop>(),
                FillGradientDegree = hasSimpleGradient ? gradient.Degree : null,
                Border = BuildBorderSnapshot(border, ResolveColor),
                HorizontalAlignmentToken = alignment.Attribute("horizontal"),
                VerticalAlignmentToken = alignment.Attribute("vertical"),
                TextRotation = ToTextRotation(alignment.UInt32Attribute("textRotation")),
                Indent = alignment.UInt32Attribute("indent"),
                WrapText = alignment.BooleanAttribute("wrapText") == true,
                ShrinkToFit = alignment.BooleanAttribute("shrinkToFit") == true,
                Locked = protection.BooleanAttribute("locked") != false,
                FormulaHidden = protection.BooleanAttribute("hidden") == true
            };
        }

        private static bool HasSameFontColor(OfficeXmlNode font, OfficeXmlNode defaultFont) {
            OfficeXmlNode color = ExcelStylesheet.StyleCollection(font, "color");
            OfficeXmlNode defaultColor = ExcelStylesheet.StyleCollection(defaultFont, "color");
            return color.Attribute("rgb") == defaultColor.Attribute("rgb")
                && color.Attribute("theme") == defaultColor.Attribute("theme")
                && color.Attribute("tint") == defaultColor.Attribute("tint")
                && color.Attribute("indexed") == defaultColor.Attribute("indexed");
        }

        private static IReadOnlyList<OfficeGradientStop> CreateGradientStopSnapshots(ExcelGradientFillInfo gradient) =>
            gradient.Stops
                .Select(stop => ExcelColor.FromArgb(stop.ColorArgb) is OfficeColor color ? new OfficeGradientStop(Math.Max(0D, Math.Min(1D, stop.Offset)), color) : (OfficeGradientStop?)null)
                .Where(stop => stop.HasValue)
                .Select(stop => stop!.Value)
                .ToArray();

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

    }
}
