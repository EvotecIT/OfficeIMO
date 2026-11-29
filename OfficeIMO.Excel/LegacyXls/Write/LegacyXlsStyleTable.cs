using OfficeIMO.Excel.OpenXml;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Excel.LegacyXls.Biff;
using OfficeIMO.OpenXml.Internal;
using System.Text;
using static OfficeIMO.Excel.ExcelStylesheet;

namespace OfficeIMO.Excel.LegacyXls.Write {
    internal sealed partial class LegacyXlsStyleTable {
        private readonly Dictionary<uint, ushort> _styleIndexMap;

        private LegacyXlsStyleTable(
            Dictionary<uint, ushort> styleIndexMap,
            IReadOnlyList<byte[]> formatRecords,
            IReadOnlyList<byte[]> cellFormatRecords,
            IReadOnlyList<byte[]> styleRecords) {
            _styleIndexMap = styleIndexMap;
            FormatRecords = formatRecords;
            CellFormatRecords = cellFormatRecords;
            StyleRecords = styleRecords;
        }

        internal IReadOnlyList<byte[]> FormatRecords { get; }

        internal IReadOnlyList<byte[]> CellFormatRecords { get; }

        internal IReadOnlyList<byte[]> StyleRecords { get; }

        internal static LegacyXlsStyleTable Create(OfficeXmlNode stylesheet, IReadOnlyList<ExcelSheet> sheets, LegacyXlsFontTable fontTable,
            IEnumerable<uint>? referencedStyleIndexes = null) {
            ArgumentNullException.ThrowIfNull(sheets);
            ArgumentNullException.ThrowIfNull(fontTable);

            SortedSet<uint> openXmlStyleIndexes = referencedStyleIndexes == null
                ? CollectReferencedStyleIndexes(sheets) : new SortedSet<uint>(referencedStyleIndexes);
            if (referencedStyleIndexes == null) openXmlStyleIndexes.Add(0U);

            List<OfficeXmlNode> openXmlCellFormats = StyleChildren(StyleCollection(stylesheet, "cellXfs"), "xf").ToList();
            List<OfficeXmlNode> openXmlCellStyleFormats = StyleChildren(StyleCollection(stylesheet, "cellStyleXfs"), "xf").ToList();
            List<OfficeXmlNode> openXmlFonts = StyleChildren(StyleCollection(stylesheet, "fonts"), "font").ToList();
            List<OfficeXmlNode> openXmlFills = StyleChildren(StyleCollection(stylesheet, "fills"), "fill").ToList();
            List<OfficeXmlNode> openXmlBorders = StyleChildren(StyleCollection(stylesheet, "borders"), "border").ToList();
            Dictionary<uint, string> customNumberFormats = ReadCustomNumberFormats(stylesheet);

            var map = new Dictionary<uint, ushort>();
            var formatRecordsById = new Dictionary<ushort, byte[]>();
            var cellFormatRecords = new List<byte[]>(BuildRequiredStyleXfPayloads());

            foreach (uint openXmlStyleIndex in openXmlStyleIndexes) {
                OfficeXmlNode cellFormat = openXmlStyleIndex < openXmlCellFormats.Count
                    ? openXmlCellFormats[(int)openXmlStyleIndex]
                    : default;

                if (openXmlStyleIndex != 0U && cellFormat.IsNone) {
                    throw new NotSupportedException($"Native XLS saving cannot resolve Open XML style index {openXmlStyleIndex}.");
                }

                OfficeXmlNode parentCellFormat = ResolveParentCellFormat(cellFormat, openXmlCellStyleFormats);
                ushort numberFormatId = ResolveNumberFormatId(openXmlStyleIndex, cellFormat, parentCellFormat, customNumberFormats, formatRecordsById);
                ushort fontIndex = ResolveFontIndex(openXmlStyleIndex, cellFormat, parentCellFormat, openXmlFonts, fontTable);
                bool applyFont = fontIndex != 0 || cellFormat.ReadBooleanAttribute("applyFont") == true;
                FillInfo fill = ResolveFill(openXmlStyleIndex, cellFormat, parentCellFormat, openXmlFills, fontTable);
                AlignmentInfo alignment = ResolveAlignment(openXmlStyleIndex, cellFormat, parentCellFormat);
                BorderInfo border = ResolveBorder(openXmlStyleIndex, cellFormat, parentCellFormat, openXmlBorders, fontTable);
                ProtectionInfo protection = ResolveProtection(cellFormat, parentCellFormat);
                map[openXmlStyleIndex] = checked((ushort)cellFormatRecords.Count);
                cellFormatRecords.Add(BuildXfPayload(numberFormatId, fontIndex, applyFont, fill, alignment, border, protection));
            }

            return new LegacyXlsStyleTable(
                map,
                formatRecordsById.OrderBy(pair => pair.Key).Select(pair => pair.Value).ToArray(),
                cellFormatRecords,
                [BuildNormalStylePayload()]);
        }

        internal static LegacyXlsStyleTable CreateDirectTabular(
            ExcelDocument document,
            LegacyXlsFontTable fontTable,
            uint? dateStyleIndex = null) =>
            Create(ExcelDocument.ReadWorkbookStyles(ExcelPartRef.Workbook(document)), Array.Empty<ExcelSheet>(), fontTable,
                dateStyleIndex.HasValue ? new[] { 0U, dateStyleIndex.Value } : null);

        internal ushort GetBiffStyleIndex(uint? openXmlStyleIndex) {
            uint index = openXmlStyleIndex ?? 0U;
            return _styleIndexMap.TryGetValue(index, out ushort biffStyleIndex)
                ? biffStyleIndex
                : throw new NotSupportedException($"Native XLS saving cannot resolve Open XML style index {index}.");
        }

        private static SortedSet<uint> CollectReferencedStyleIndexes(IReadOnlyList<ExcelSheet> sheets) {
            var indexes = new SortedSet<uint>();
            foreach (ExcelSheet sheet in sheets) {
                foreach (ExcelColumnInfo column in sheet.GetColumnDefinitions()) {
                    if (column.StyleIndex.HasValue) {
                        indexes.Add(column.StyleIndex.Value);
                    }
                }

                foreach (ExcelRowInfo row in sheet.GetRowDefinitions()) {
                    if (row.StyleIndex.HasValue) {
                        indexes.Add(row.StyleIndex.Value);
                    }
                }

                const int spreadsheet = OfficeXmlNamespaces.SpreadsheetML;
                OfficeXmlNode sheetData = sheet.WorksheetGridRoot.Child(spreadsheet, "sheetData");
                foreach (OfficeXmlNode row in sheetData.Children(spreadsheet, "row")) {
                    foreach (OfficeXmlNode cell in row.Children(spreadsheet, "c")) {
                        if (cell.UInt32Attribute("s") is uint styleIndex) {
                            indexes.Add(styleIndex);
                        }
                    }
                }
            }

            return indexes;
        }

        private static OfficeXmlNode ResolveParentCellFormat(OfficeXmlNode cellFormat, IReadOnlyList<OfficeXmlNode> openXmlCellStyleFormats) {
            if (cellFormat.ReadUInt32Attribute("xfId") is not uint parentIndex || parentIndex >= openXmlCellStyleFormats.Count) {
                return default;
            }

            return openXmlCellStyleFormats[(int)parentIndex];
        }

        private static ushort ResolveNumberFormatId(
            uint openXmlStyleIndex,
            OfficeXmlNode cellFormat,
            OfficeXmlNode parentCellFormat,
            IReadOnlyDictionary<uint, string> customNumberFormats,
            Dictionary<ushort, byte[]> formatRecordsById) {
            if (cellFormat.IsNone && parentCellFormat.IsNone) {
                return 0;
            }

            ThrowIfUnsupportedStyleFacet(openXmlStyleIndex, cellFormat);
            ThrowIfUnsupportedStyleFacet(openXmlStyleIndex, parentCellFormat);

            uint numberFormatId = cellFormat.ReadUInt32Attribute("numFmtId") ?? parentCellFormat.ReadUInt32Attribute("numFmtId") ?? 0U;
            customNumberFormats.TryGetValue(numberFormatId, out string? formatCode);
            return ResolveNumberFormatId(openXmlStyleIndex, numberFormatId, formatCode, formatRecordsById);
        }

        private static Dictionary<uint, string> ReadCustomNumberFormats(OfficeXmlNode stylesheet) {
            var formats = new Dictionary<uint, string>();
            foreach (OfficeXmlNode format in StyleChildren(StyleCollection(stylesheet, "numFmts"), "numFmt")) {
                if (format.ReadUInt32Attribute("numFmtId") is uint id && format.Attribute("formatCode") is string code) {
                    formats.Add(id, code);
                }
            }

            return formats;
        }

        private static ushort ResolveNumberFormatId(uint openXmlStyleIndex, uint numberFormatId,
            string? formatCode, Dictionary<ushort, byte[]> formatRecordsById) {
            if (numberFormatId > ushort.MaxValue) {
                throw new NotSupportedException($"Native XLS saving supports BIFF8 number format ids up to {ushort.MaxValue}.");
            }

            ushort biffNumberFormatId = checked((ushort)numberFormatId);
            if (biffNumberFormatId == 0 || BiffBuiltInNumberFormat.TryGetCode(biffNumberFormatId, out _)) {
                return biffNumberFormatId;
            }

            if (formatCode == null || string.IsNullOrWhiteSpace(formatCode)) {
                throw new NotSupportedException($"Native XLS saving cannot resolve custom number format id {numberFormatId} for Open XML style index {openXmlStyleIndex}.");
            }

            if (!formatRecordsById.ContainsKey(biffNumberFormatId)) {
                formatRecordsById.Add(biffNumberFormatId, BuildFormatPayload(biffNumberFormatId, formatCode));
            }

            return biffNumberFormatId;
        }

        private static ushort ResolveFontIndex(
            uint openXmlStyleIndex,
            OfficeXmlNode cellFormat,
            OfficeXmlNode parentCellFormat,
            IReadOnlyList<OfficeXmlNode> openXmlFonts,
            LegacyXlsFontTable fontTable) {
            uint? fontIdValue = cellFormat.ReadUInt32Attribute("fontId") ?? parentCellFormat.ReadUInt32Attribute("fontId");
            if (fontIdValue == null) {
                return 0;
            }

            uint fontId = fontIdValue.Value;
            if (fontId >= openXmlFonts.Count) {
                if (fontId == 0U) {
                    return 0;
                }

                throw new NotSupportedException($"Native XLS saving cannot resolve font id {fontId} for Open XML style index {openXmlStyleIndex}.");
            }

            OfficeXmlNode font = openXmlFonts[(int)fontId];
            ThrowIfStyleExtensionsPresent(openXmlStyleIndex, font, "font style");
            if (!fontTable.TryGetFontIndex(font, out ushort fontIndex, out string? reason)) {
                throw new NotSupportedException($"Native XLS saving does not yet support {reason ?? "cell font settings"} for Open XML style index {openXmlStyleIndex}.");
            }

            return fontIndex;
        }

        private static FillInfo ResolveFill(
            uint openXmlStyleIndex,
            OfficeXmlNode cellFormat,
            OfficeXmlNode parentCellFormat,
            IReadOnlyList<OfficeXmlNode> openXmlFills,
            LegacyXlsFontTable fontTable) {
            uint? fillIdValue = cellFormat.ReadUInt32Attribute("fillId") ?? parentCellFormat.ReadUInt32Attribute("fillId");
            if (fillIdValue == null || fillIdValue.Value == 0U) {
                return FillInfo.None;
            }

            uint fillId = fillIdValue.Value;
            if (fillId >= openXmlFills.Count) {
                throw new NotSupportedException($"Native XLS saving cannot resolve fill id {fillId} for Open XML style index {openXmlStyleIndex}.");
            }

            OfficeXmlNode fill = openXmlFills[(int)fillId];
            ThrowIfStyleExtensionsPresent(openXmlStyleIndex, fill, "fill style");
            ThrowIfMultipleStyleChildren(openXmlStyleIndex, fill, "fill style", "gradientFill", "gradient fill");
            ThrowIfMultipleStyleChildren(openXmlStyleIndex, fill, "fill style", "patternFill", "pattern fill");
            if (StyleCollection(fill, "gradientFill").Exists) {
                throw new NotSupportedException($"Native XLS saving does not yet support gradient fills for Open XML style index {openXmlStyleIndex}.");
            }

            OfficeXmlNode patternFill = StyleCollection(fill, "patternFill");
            string? patternType = patternFill.Attribute("patternType");
            if (patternType is null or "none") {
                return FillInfo.None;
            }

            ThrowIfMultipleStyleChildren(openXmlStyleIndex, patternFill, "fill style", "fgColor", "foreground color");
            ThrowIfMultipleStyleChildren(openXmlStyleIndex, patternFill, "fill style", "bgColor", "background color");

            byte pattern = ToFillPatternCode(openXmlStyleIndex, patternType);

            OfficeXmlNode foregroundColor = StyleCollection(patternFill, "fgColor");
            OfficeXmlNode backgroundColor = StyleCollection(patternFill, "bgColor");
            if (foregroundColor.IsNone) foregroundColor = backgroundColor;
            if (backgroundColor.IsNone) backgroundColor = foregroundColor;
            if (foregroundColor.IsNone) {
                return FillInfo.None;
            }

            ushort foregroundIndex = ResolveFillColorIndex(openXmlStyleIndex, foregroundColor, "foreground", fontTable);
            ushort backgroundIndex = ResolveFillColorIndex(openXmlStyleIndex, backgroundColor, "background", fontTable);
            return new FillInfo(pattern, foregroundIndex, backgroundIndex);
        }

        private static byte ToFillPatternCode(uint openXmlStyleIndex, string pattern) {
            if (pattern == "solid") return 1;
            if (pattern == "mediumGray") return 2;
            if (pattern == "darkGray") return 3;
            if (pattern == "lightGray") return 4;
            if (pattern == "darkHorizontal") return 5;
            if (pattern == "darkVertical") return 6;
            if (pattern == "darkDown") return 7;
            if (pattern == "darkUp") return 8;
            if (pattern == "darkGrid") return 9;
            if (pattern == "darkTrellis") return 10;
            if (pattern == "lightHorizontal") return 11;
            if (pattern == "lightVertical") return 12;
            if (pattern == "lightDown") return 13;
            if (pattern == "lightUp") return 14;
            if (pattern == "lightGrid") return 15;
            if (pattern == "lightTrellis") return 16;
            if (pattern == "gray125") return 17;
            if (pattern == "gray0625") return 18;
            throw new NotSupportedException($"Native XLS saving does not yet support fill pattern '{pattern}' for Open XML style index {openXmlStyleIndex}.");
        }

        private static ushort ResolveFillColorIndex(
            uint openXmlStyleIndex,
            OfficeXmlNode color,
            string role,
            LegacyXlsFontTable fontTable) {
            if (!fontTable.TryGetColorIndex(color, $"cell fill {role}", "colors", out ushort colorIndex, out string? reason)) {
                throw new NotSupportedException($"Native XLS saving does not yet support {reason ?? "cell fill colors"} for Open XML style index {openXmlStyleIndex}.");
            }

            if (colorIndex > 0x007f) {
                throw new NotSupportedException($"Native XLS saving does not yet support cell fill {role} color indexes above 0x007F for Open XML style index {openXmlStyleIndex}.");
            }

            return colorIndex;
        }

        private static AlignmentInfo ResolveAlignment(uint openXmlStyleIndex, OfficeXmlNode cellFormat, OfficeXmlNode parentCellFormat) {
            OfficeXmlNode cellAlignment = StyleCollection(cellFormat, "alignment");
            OfficeXmlNode alignment = cellAlignment.Exists ? cellAlignment : StyleCollection(parentCellFormat, "alignment");
            if (alignment.IsNone) {
                return AlignmentInfo.None;
            }

            ThrowIfStyleExtensionsPresent(openXmlStyleIndex, alignment, "alignment style");
            byte horizontal = ToHorizontalAlignmentCode(openXmlStyleIndex, alignment.Attribute("horizontal"));
            byte vertical = ToVerticalAlignmentCode(openXmlStyleIndex, alignment.Attribute("vertical"));
            bool wrapText = alignment.ReadBooleanAttribute("wrapText") == true;
            byte textRotation = ToTextRotationCode(openXmlStyleIndex, alignment.ReadUInt32Attribute("textRotation"));
            byte indent = ToIndentCode(openXmlStyleIndex, alignment.ReadUInt32Attribute("indent"));
            bool shrinkToFit = alignment.ReadBooleanAttribute("shrinkToFit") == true;
            byte readingOrder = ToReadingOrderCode(openXmlStyleIndex, alignment.ReadUInt32Attribute("readingOrder"));
            bool hasAlignment = cellFormat.ReadBooleanAttribute("applyAlignment") == true
                || alignment.Attribute("horizontal") != null
                || alignment.Attribute("vertical") != null
                || alignment.Attribute("wrapText") != null
                || alignment.Attribute("textRotation") != null
                || alignment.Attribute("indent") != null
                || alignment.Attribute("shrinkToFit") != null
                || alignment.Attribute("readingOrder") != null
                || (cellAlignment.IsNone && parentCellFormat.ReadBooleanAttribute("applyAlignment") == true);

            if (!hasAlignment) {
                return AlignmentInfo.None;
            }

            return new AlignmentInfo(horizontal, vertical, wrapText, textRotation, indent, shrinkToFit, readingOrder, hasAlignment);
        }

        private static byte ToHorizontalAlignmentCode(uint openXmlStyleIndex, string? token) {
            if (token == null) return 0;
            if (ExcelOpenXmlValueTypeExtensions.TryParseOpenXmlValue(token, out ExcelHorizontalAlignment value)) {
                if (value == ExcelHorizontalAlignment.General) return 0;
                if (value == ExcelHorizontalAlignment.Left) return 1;
                if (value == ExcelHorizontalAlignment.Center) return 2;
                if (value == ExcelHorizontalAlignment.Right) return 3;
                if (value == ExcelHorizontalAlignment.Fill) return 4;
                if (value == ExcelHorizontalAlignment.Justify) return 5;
                if (value == ExcelHorizontalAlignment.CenterContinuous) return 6;
                if (value == ExcelHorizontalAlignment.Distributed) return 7;
            }

            throw new NotSupportedException($"Native XLS saving does not yet support horizontal alignment '{token}' for Open XML style index {openXmlStyleIndex}.");
        }

        private static byte ToVerticalAlignmentCode(uint openXmlStyleIndex, string? token) {
            if (token == null) return 2;
            if (ExcelOpenXmlValueTypeExtensions.TryParseOpenXmlValue(token, out ExcelVerticalAlignment value)) {
                if (value == ExcelVerticalAlignment.Top) return 0;
                if (value == ExcelVerticalAlignment.Center) return 1;
                if (value == ExcelVerticalAlignment.Bottom) return 2;
                if (value == ExcelVerticalAlignment.Justify) return 3;
                if (value == ExcelVerticalAlignment.Distributed) return 4;
            }

            throw new NotSupportedException($"Native XLS saving does not yet support vertical alignment '{token}' for Open XML style index {openXmlStyleIndex}.");
        }

        private static byte ToTextRotationCode(uint openXmlStyleIndex, uint? value) {
            if (value == null) {
                return 0;
            }

            uint rotation = value.Value;
            if (rotation <= 180 || rotation == 255) {
                return checked((byte)rotation);
            }

            throw new NotSupportedException($"Native XLS saving does not yet support text rotation {rotation} for Open XML style index {openXmlStyleIndex}.");
        }

        private static byte ToIndentCode(uint openXmlStyleIndex, uint? value) {
            if (value == null) {
                return 0;
            }

            uint indent = value.Value;
            if (indent <= 15) {
                return checked((byte)indent);
            }

            throw new NotSupportedException($"Native XLS saving supports BIFF8 indentation levels up to 15; Open XML style index {openXmlStyleIndex} uses {indent}.");
        }

        private static byte ToReadingOrderCode(uint openXmlStyleIndex, uint? value) {
            if (value == null) {
                return 0;
            }

            uint readingOrder = value.Value;
            if (readingOrder <= 2) {
                return checked((byte)readingOrder);
            }

            throw new NotSupportedException($"Native XLS saving does not yet support reading order {readingOrder} for Open XML style index {openXmlStyleIndex}.");
        }

        private static void ThrowIfUnsupportedStyleFacet(uint openXmlStyleIndex, OfficeXmlNode cellFormat) {
            if (cellFormat.IsNone) {
                return;
            }

            bool unsupported = cellFormat.ReadBooleanAttribute("pivotButton") == true;

            ThrowIfStyleExtensionsPresent(openXmlStyleIndex, cellFormat, "cell-format style");
            ThrowIfMultipleStyleChildren(openXmlStyleIndex, cellFormat, "cell-format style", "alignment", "alignment");
            ThrowIfMultipleStyleChildren(openXmlStyleIndex, cellFormat, "cell-format style", "protection", "protection");
            if (unsupported) {
                throw new NotSupportedException($"Native XLS saving currently supports number-format, basic font, solid/patterned fill, BIFF-backed alignment, basic border, cell-protection, and quote-prefix styles; Open XML style index {openXmlStyleIndex} uses unsupported style facets.");
            }
        }

        private static void ThrowIfStyleExtensionsPresent(uint openXmlStyleIndex, OfficeXmlNode element, string subject) {
            if (StyleCollection(element, "extLst").Exists) {
                throw new NotSupportedException($"Native XLS saving does not yet support {subject} extension payloads for Open XML style index {openXmlStyleIndex}.");
            }
        }

        private static void ThrowIfMultipleStyleChildren(uint openXmlStyleIndex, OfficeXmlNode element, string subject, string name, string elementName) {
            if (StyleChildren(element, name).Take(2).Count() > 1) {
                throw new NotSupportedException($"Native XLS saving does not yet support {subject} with duplicate {elementName} elements for Open XML style index {openXmlStyleIndex}.");
            }
        }

        private static ProtectionInfo ResolveProtection(OfficeXmlNode cellFormat, OfficeXmlNode parentCellFormat) {
            OfficeXmlNode cellProtection = StyleCollection(cellFormat, "protection");
            OfficeXmlNode protection = cellProtection.Exists ? cellProtection : StyleCollection(parentCellFormat, "protection");
            bool quotePrefix = cellFormat.ReadBooleanAttribute("quotePrefix")
                ?? parentCellFormat.ReadBooleanAttribute("quotePrefix")
                ?? false;
            bool hasProtection = cellFormat.ReadBooleanAttribute("applyProtection") == true
                || protection.Exists
                || (cellProtection.IsNone && parentCellFormat.ReadBooleanAttribute("applyProtection") == true);
            if (!hasProtection && !quotePrefix) {
                return ProtectionInfo.Default;
            }

            bool locked = protection.ReadBooleanAttribute("locked") ?? true;
            bool formulaHidden = protection.ReadBooleanAttribute("hidden") == true;
            return new ProtectionInfo(locked, formulaHidden, quotePrefix, hasProtection);
        }

        private static BorderInfo ResolveBorder(
            uint openXmlStyleIndex,
            OfficeXmlNode cellFormat,
            OfficeXmlNode parentCellFormat,
            IReadOnlyList<OfficeXmlNode> openXmlBorders,
            LegacyXlsFontTable fontTable) {
            uint? borderIdValue = cellFormat.ReadUInt32Attribute("borderId") ?? parentCellFormat.ReadUInt32Attribute("borderId");
            if (borderIdValue == null || borderIdValue.Value == 0U) {
                return BorderInfo.None;
            }

            uint borderId = borderIdValue.Value;
            if (borderId >= openXmlBorders.Count) {
                throw new NotSupportedException($"Native XLS saving cannot resolve border id {borderId} for Open XML style index {openXmlStyleIndex}.");
            }

            OfficeXmlNode border = openXmlBorders[(int)borderId];
            ThrowIfStyleExtensionsPresent(openXmlStyleIndex, border, "border style");
            ThrowIfMultipleStyleChildren(openXmlStyleIndex, border, "border style", "left", "left border");
            ThrowIfMultipleStyleChildren(openXmlStyleIndex, border, "border style", "right", "right border");
            ThrowIfMultipleStyleChildren(openXmlStyleIndex, border, "border style", "top", "top border");
            ThrowIfMultipleStyleChildren(openXmlStyleIndex, border, "border style", "bottom", "bottom border");
            ThrowIfMultipleStyleChildren(openXmlStyleIndex, border, "border style", "diagonal", "diagonal border");
            BorderSideInfo left = ResolveBorderSide(openXmlStyleIndex, StyleCollection(border, "left"), "left", fontTable);
            BorderSideInfo right = ResolveBorderSide(openXmlStyleIndex, StyleCollection(border, "right"), "right", fontTable);
            BorderSideInfo top = ResolveBorderSide(openXmlStyleIndex, StyleCollection(border, "top"), "top", fontTable);
            BorderSideInfo bottom = ResolveBorderSide(openXmlStyleIndex, StyleCollection(border, "bottom"), "bottom", fontTable);
            bool diagonalUp = border.ReadBooleanAttribute("diagonalUp") == true;
            bool diagonalDown = border.ReadBooleanAttribute("diagonalDown") == true;
            BorderSideInfo diagonal = diagonalUp || diagonalDown
                ? ResolveBorderSide(openXmlStyleIndex, StyleCollection(border, "diagonal"), "diagonal", fontTable)
                : BorderSideInfo.None;

            bool hasBorder = left.HasBorder
                || right.HasBorder
                || top.HasBorder
                || bottom.HasBorder
                || diagonal.HasBorder;
            if (!hasBorder) {
                return BorderInfo.None;
            }

            return new BorderInfo(left, right, top, bottom, diagonal, diagonalUp, diagonalDown);
        }

        private static BorderSideInfo ResolveBorderSide(
            uint openXmlStyleIndex,
            OfficeXmlNode side,
            string role,
            LegacyXlsFontTable fontTable) {
            byte style = ToBorderStyleCode(openXmlStyleIndex, side.Attribute("style"), role);
            if (style == 0) {
                return BorderSideInfo.None;
            }

            ThrowIfMultipleStyleChildren(openXmlStyleIndex, side, $"border {role} side", "color", "color");
            OfficeXmlNode color = StyleCollection(side, "color");
            if (!fontTable.TryGetColorIndex(color, $"cell border {role}", "colors", out ushort colorIndex, out string? reason)) {
                throw new NotSupportedException($"Native XLS saving does not yet support {reason ?? "cell border colors"} for Open XML style index {openXmlStyleIndex}.");
            }

            if (colorIndex == 0x7fff) {
                colorIndex = 0x0040;
            }

            if (colorIndex > 0x007f) {
                throw new NotSupportedException($"Native XLS saving does not yet support cell border {role} color indexes above 0x007F for Open XML style index {openXmlStyleIndex}.");
            }

            return new BorderSideInfo(style, colorIndex);
        }

        private static byte ToBorderStyleCode(uint openXmlStyleIndex, string? token, string role) {
            if (token == null) return 0;
            if (ExcelOpenXmlValueTypeExtensions.TryParseOpenXmlValue(token, out ExcelBorderStyle value)) {
                if (value == ExcelBorderStyle.None) return 0;
                if (value == ExcelBorderStyle.Thin) return 1;
                if (value == ExcelBorderStyle.Medium) return 2;
                if (value == ExcelBorderStyle.Dashed) return 3;
                if (value == ExcelBorderStyle.Dotted) return 4;
                if (value == ExcelBorderStyle.Thick) return 5;
                if (value == ExcelBorderStyle.Double) return 6;
                if (value == ExcelBorderStyle.Hair) return 7;
                if (value == ExcelBorderStyle.MediumDashed) return 8;
                if (value == ExcelBorderStyle.DashDot) return 9;
                if (value == ExcelBorderStyle.MediumDashDot) return 10;
                if (value == ExcelBorderStyle.DashDotDot) return 11;
                if (value == ExcelBorderStyle.MediumDashDotDot) return 12;
                if (value == ExcelBorderStyle.SlantDashDot) return 13;
            }

            throw new NotSupportedException($"Native XLS saving does not yet support {role} border style '{token}' for Open XML style index {openXmlStyleIndex}.");
        }

        private static byte[] BuildFormatPayload(ushort formatId, string formatCode) {
            byte[] formatBytes = EncodeUnicodeString(formatCode, out byte flags);
            if (formatCode.Length > ushort.MaxValue || 5L + formatBytes.Length > ushort.MaxValue) {
                throw new NotSupportedException($"Native XLS saving does not yet support custom number format lengths outside BIFF8 limits for format id {formatId}.");
            }

            using var stream = new MemoryStream();
            WriteUInt16(stream, formatId);
            WriteUInt16(stream, checked((ushort)formatCode.Length));
            stream.WriteByte(flags);
            stream.Write(formatBytes, 0, formatBytes.Length);
            return stream.ToArray();
        }

        private static byte[] BuildXfPayload(ushort numberFormatId, ushort fontIndex, bool applyFont, FillInfo fill, AlignmentInfo alignment, BorderInfo border, ProtectionInfo protection) {
            byte[] payload = new byte[20];
            WriteUInt16(payload, 0, fontIndex);
            WriteUInt16(payload, 2, numberFormatId);
            WriteUInt16(payload, 4, protection.Options);
            payload[6] = 0x20;
            ushort attributes = 0;
            uint sideBits = 0;
            uint topBottomAndFillBits = 0;
            if (numberFormatId != 0) {
                attributes |= 0x0400;
            }

            if (applyFont) {
                attributes |= 0x0800;
            }

            if (fill.HasFill) {
                attributes |= 0x4000;
                topBottomAndFillBits |= (uint)fill.Pattern << 26;
                ushort fillColors = checked((ushort)((fill.BackgroundColorIndex << 7) | fill.ForegroundColorIndex));
                WriteUInt16(payload, 18, fillColors);
            } else {
                WriteUInt16(payload, 18, 0x20c0);
            }

            if (border.HasBorder) {
                attributes |= 0x2000;
                sideBits |= border.Left.Style;
                sideBits |= (uint)border.Right.Style << 4;
                sideBits |= (uint)border.Top.Style << 8;
                sideBits |= (uint)border.Bottom.Style << 12;
                sideBits |= (uint)border.Left.ColorIndex << 16;
                sideBits |= (uint)border.Right.ColorIndex << 23;
                if (border.DiagonalDown) {
                    sideBits |= 1U << 30;
                }

                if (border.DiagonalUp) {
                    sideBits |= 1U << 31;
                }

                topBottomAndFillBits |= border.Top.ColorIndex;
                topBottomAndFillBits |= (uint)border.Bottom.ColorIndex << 7;
                topBottomAndFillBits |= (uint)border.Diagonal.ColorIndex << 14;
                topBottomAndFillBits |= (uint)border.Diagonal.Style << 21;
            }

            if (protection.HasProtection) {
                attributes |= 0x8000;
            }

            if (alignment.HasAlignment) {
                attributes |= 0x1000;
                payload[6] = checked((byte)(alignment.Horizontal | (alignment.WrapText ? 0x08 : 0) | (alignment.Vertical << 4)));
                payload[7] = alignment.TextRotation;
                attributes |= alignment.ExtendedOptions;
            }

            WriteUInt16(payload, 8, attributes);
            WriteUInt32(payload, 10, sideBits);
            WriteUInt32(payload, 14, topBottomAndFillBits);
            return payload;
        }

        private static IReadOnlyList<byte[]> BuildRequiredStyleXfPayloads() => [
            BuildStyleXfPayload(0, 0x0000),
            BuildStyleXfPayload(1, 0xf400),
            BuildStyleXfPayload(1, 0xf400),
            BuildStyleXfPayload(2, 0xf400),
            BuildStyleXfPayload(2, 0xf400),
            BuildStyleXfPayload(0, 0xf400),
            BuildStyleXfPayload(0, 0xf400),
            BuildStyleXfPayload(0, 0xf400),
            BuildStyleXfPayload(0, 0xf400),
            BuildStyleXfPayload(0, 0xf400),
            BuildStyleXfPayload(0, 0xf400),
            BuildStyleXfPayload(0, 0xf400),
            BuildStyleXfPayload(0, 0xf400),
            BuildStyleXfPayload(0, 0xf400),
            BuildStyleXfPayload(0, 0xf400)
        ];

        private static byte[] BuildStyleXfPayload(ushort fontIndex, ushort attributes) {
            byte[] payload = [
                0x00, 0x00, 0x00, 0x00, 0xf5, 0xff, 0x20, 0x00, 0x00, 0x00,
                0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0xc0, 0x20
            ];
            WriteUInt16(payload, 0, fontIndex);
            WriteUInt16(payload, 8, attributes);
            return payload;
        }

        private static byte[] BuildNormalStylePayload() => [0x00, 0x80, 0x00, 0xff];

        private static byte[] EncodeUnicodeString(string text, out byte flags) {
            if (CanUseCompressedString(text)) {
                flags = 0;
                return Encoding.ASCII.GetBytes(text);
            }

            flags = 1;
            return Encoding.Unicode.GetBytes(text);
        }

        private static bool CanUseCompressedString(string text) {
            for (int i = 0; i < text.Length; i++) {
                if (text[i] > 0x7f) {
                    return false;
                }
            }

            return true;
        }

        private static void WriteUInt16(Stream stream, ushort value) {
            stream.WriteByte((byte)(value & 0xff));
            stream.WriteByte((byte)((value >> 8) & 0xff));
        }

        private static void WriteUInt16(byte[] buffer, int offset, ushort value) {
            buffer[offset] = (byte)(value & 0xff);
            buffer[offset + 1] = (byte)((value >> 8) & 0xff);
        }

        private static void WriteUInt32(byte[] buffer, int offset, uint value) {
            buffer[offset] = (byte)(value & 0xff);
            buffer[offset + 1] = (byte)((value >> 8) & 0xff);
            buffer[offset + 2] = (byte)((value >> 16) & 0xff);
            buffer[offset + 3] = (byte)((value >> 24) & 0xff);
        }

        private readonly struct FillInfo {
            internal static readonly FillInfo None = new FillInfo(0, 0, 0);

            internal FillInfo(byte pattern, ushort foregroundColorIndex, ushort backgroundColorIndex) {
                Pattern = pattern;
                ForegroundColorIndex = foregroundColorIndex;
                BackgroundColorIndex = backgroundColorIndex;
            }

            internal byte Pattern { get; }
            internal ushort ForegroundColorIndex { get; }
            internal ushort BackgroundColorIndex { get; }
            internal bool HasFill => Pattern != 0;
        }

        private readonly struct BorderSideInfo {
            internal static readonly BorderSideInfo None = new BorderSideInfo(0, 0);

            internal BorderSideInfo(byte style, ushort colorIndex) {
                Style = style;
                ColorIndex = colorIndex;
            }

            internal byte Style { get; }
            internal ushort ColorIndex { get; }
            internal bool HasBorder => Style != 0;
        }

        private readonly struct BorderInfo {
            internal static readonly BorderInfo None = new BorderInfo(BorderSideInfo.None, BorderSideInfo.None, BorderSideInfo.None, BorderSideInfo.None, BorderSideInfo.None, diagonalUp: false, diagonalDown: false);

            internal BorderInfo(BorderSideInfo left, BorderSideInfo right, BorderSideInfo top, BorderSideInfo bottom, BorderSideInfo diagonal, bool diagonalUp, bool diagonalDown) {
                Left = left;
                Right = right;
                Top = top;
                Bottom = bottom;
                Diagonal = diagonal;
                DiagonalUp = diagonalUp;
                DiagonalDown = diagonalDown;
            }

            internal BorderSideInfo Left { get; }
            internal BorderSideInfo Right { get; }
            internal BorderSideInfo Top { get; }
            internal BorderSideInfo Bottom { get; }
            internal BorderSideInfo Diagonal { get; }
            internal bool DiagonalUp { get; }
            internal bool DiagonalDown { get; }
            internal bool HasBorder => Left.HasBorder || Right.HasBorder || Top.HasBorder || Bottom.HasBorder || Diagonal.HasBorder;
        }

        private readonly struct ProtectionInfo {
            internal static readonly ProtectionInfo Default = new ProtectionInfo(locked: true, formulaHidden: false, quotePrefix: false, hasProtection: false);

            internal ProtectionInfo(bool locked, bool formulaHidden, bool quotePrefix, bool hasProtection) {
                Locked = locked;
                FormulaHidden = formulaHidden;
                QuotePrefix = quotePrefix;
                HasProtection = hasProtection;
            }

            internal bool Locked { get; }
            internal bool FormulaHidden { get; }
            internal bool QuotePrefix { get; }
            internal bool HasProtection { get; }
            internal ushort Options => checked((ushort)((Locked ? 0x0001 : 0) | (FormulaHidden ? 0x0002 : 0) | (QuotePrefix ? 0x0008 : 0)));
        }

        private readonly struct AlignmentInfo {
            internal static readonly AlignmentInfo None = new AlignmentInfo(0, 0, wrapText: false, textRotation: 0, indent: 0, shrinkToFit: false, readingOrder: 0, hasAlignment: false);

            internal AlignmentInfo(byte horizontal, byte vertical, bool wrapText, byte textRotation, byte indent, bool shrinkToFit, byte readingOrder, bool hasAlignment) {
                Horizontal = horizontal;
                Vertical = vertical;
                WrapText = wrapText;
                TextRotation = textRotation;
                Indent = indent;
                ShrinkToFit = shrinkToFit;
                ReadingOrder = readingOrder;
                HasAlignment = hasAlignment;
            }

            internal byte Horizontal { get; }
            internal byte Vertical { get; }
            internal bool WrapText { get; }
            internal byte TextRotation { get; }
            internal byte Indent { get; }
            internal bool ShrinkToFit { get; }
            internal byte ReadingOrder { get; }

            internal ushort ExtendedOptions => checked((ushort)(Indent | (ShrinkToFit ? 0x10 : 0) | (ReadingOrder << 6)));

            internal bool HasAlignment { get; }
        }
    }
}
