using OfficeIMO.Core.Internal;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Excel.OpenXml;
using OfficeIMO.OpenXml.Internal;
using OfficeIMO.Excel.LegacyXls.Biff;
using System.Text;
using static OfficeIMO.Excel.ExcelStylesheet;

namespace OfficeIMO.Excel.LegacyXls.Write {
    internal sealed partial class LegacyXlsStyleTable {
        private const int Namespace = OfficeXmlNamespaces.SpreadsheetML;
        private readonly Dictionary<uint, ushort> _styleIndexMap;

        private LegacyXlsStyleTable(
            Dictionary<uint, ushort> styleIndexMap,
            IReadOnlyList<byte[]> formatRecords,
            IReadOnlyList<byte[]> cellFormatRecords,
            IReadOnlyList<byte[]> styleRecords) {
            _styleIndexMap = styleIndexMap;
            _formatRecords = formatRecords.ToList();
            CellFormatRecords = cellFormatRecords;
            StyleRecords = styleRecords;
        }

        private readonly List<byte[]> _formatRecords;

        internal IReadOnlyList<byte[]> FormatRecords => _formatRecords;

        /// <summary>The number of a format code, which charts use beside the formats of the cells.</summary>
        internal ushort GetOrAddNumberFormatId(string formatCode) {
            for (ushort id = 0; id < 50; id++) {
                if (BiffBuiltInNumberFormat.TryGetCode(id, out string? code) && string.Equals(code, formatCode, StringComparison.OrdinalIgnoreCase)) return id;
            }
            int last = 163;
            foreach (byte[] record in _formatRecords) {
                int id = record[0] | record[1] << 8;
                if (FormatRecordMatches(record, (ushort)id, formatCode)) return (ushort)id;
                last = Math.Max(last, id);
            }
            if (last == ushort.MaxValue) return 0;
            _formatRecords.Add(BuildFormatPayload((ushort)(last + 1), formatCode));
            return (ushort)(last + 1);
        }

        internal IReadOnlyList<byte[]> CellFormatRecords { get; }

        /// <summary>The XFExt records of the cell formats whose colors the palette has no room for.</summary>
        internal IReadOnlyList<byte[]> CellFormatExtensionRecords { get; private init; } = Array.Empty<byte[]>();

        // The XFExt properties of a style, by its Open XML index.
        private Dictionary<uint, byte[]> ExtendedProperties { get; init; } = new();

        internal IReadOnlyList<byte[]> StyleRecords { get; }

        private HashSet<uint> VisibleOnBlankCells { get; init; } = new();

        /// <summary>Whether a style shows on a cell without a value: it has a fill or a border.</summary>
        internal bool ShowsOnBlankCells(uint? openXmlStyleIndex) => VisibleOnBlankCells.Contains(openXmlStyleIndex ?? 0U);

        internal static LegacyXlsStyleTable Create(ExcelDocument document, IReadOnlyList<ExcelSheet> sheets, LegacyXlsFontTable fontTable,
            IEnumerable<uint>? referencedStyleIndexes = null) {
            ArgumentNullException.ThrowIfNull(document);
            return Create(ExcelDocument.ReadWorkbookStyles(ExcelPartRef.Workbook(document)), sheets, fontTable, referencedStyleIndexes);
        }

        internal static LegacyXlsStyleTable Create(OfficeXmlNode stylesheet, IReadOnlyList<ExcelSheet> sheets, LegacyXlsFontTable fontTable,
            IEnumerable<uint>? referencedStyleIndexes = null) {
            ArgumentNullException.ThrowIfNull(sheets);

            SortedSet<uint> indexes = referencedStyleIndexes == null
                ? CollectReferencedStyleIndexes(sheets) : new SortedSet<uint>(referencedStyleIndexes);
            if (referencedStyleIndexes == null) indexes.Add(0U);

            return Create(stylesheet, indexes, fontTable);
        }

        internal static LegacyXlsStyleTable Create(OfficeXmlNode stylesheet, IEnumerable<uint> openXmlStyleIndexes, LegacyXlsFontTable fontTable) {
            ArgumentNullException.ThrowIfNull(fontTable);
            List<OfficeXmlNode> openXmlCellFormats = ReadStyleCollection(stylesheet, "cellXfs", "xf");
            List<OfficeXmlNode> openXmlCellStyleFormats = ReadStyleCollection(stylesheet, "cellStyleXfs", "xf");
            List<OfficeXmlNode> openXmlFonts = ReadStyleCollection(stylesheet, "fonts", "font");
            List<OfficeXmlNode> openXmlFills = ReadStyleCollection(stylesheet, "fills", "fill");
            List<OfficeXmlNode> openXmlBorders = ReadStyleCollection(stylesheet, "borders", "border");
            var customNumberFormats = new Dictionary<uint, string>();
            foreach (OfficeXmlNode format in StyleChildren(StyleCollection(stylesheet, "numFmts"), "numFmt")) {
                if (format.ReadUInt32Attribute("numFmtId") is uint id && format.Attribute("formatCode") is { } code) {
                    customNumberFormats.Add(id, code);
                }
            }

            var map = new Dictionary<uint, ushort>();
            var formatRecordsById = new Dictionary<ushort, byte[]>();
            var cellFormatRecords = new List<byte[]>(BuildRequiredStyleXfPayloads());
            var visibleOnBlankCells = new HashSet<uint>();
            var extendedProperties = new Dictionary<uint, byte[]>();

            foreach (uint openXmlStyleIndex in openXmlStyleIndexes) {
                OfficeXmlNode cellFormat = openXmlStyleIndex < openXmlCellFormats.Count
                    ? openXmlCellFormats[(int)openXmlStyleIndex]
                    : default;

                if (openXmlStyleIndex != 0U && cellFormat.IsNone) {
                    // Cells with a style that doesn't exist are written with the default style.
                    OmitStyle($"Native XLS saving cannot resolve Open XML style index {openXmlStyleIndex}.");
                }

                OfficeXmlNode parentCellFormat = ResolveParentCellFormat(openXmlStyleIndex, cellFormat, openXmlCellStyleFormats);
                ushort numberFormatId = ResolveNumberFormatId(openXmlStyleIndex, cellFormat, parentCellFormat, customNumberFormats, formatRecordsById);
                ushort fontIndex = ResolveFontIndex(openXmlStyleIndex, cellFormat, parentCellFormat, openXmlFonts, fontTable);
                bool applyFont = fontIndex != 0 || cellFormat.ReadBooleanAttribute("applyFont") == true;
                FillInfo fill = ResolveFill(openXmlStyleIndex, cellFormat, parentCellFormat, openXmlFills, fontTable);
                AlignmentInfo alignment = ResolveAlignment(openXmlStyleIndex, cellFormat, parentCellFormat);
                BorderInfo border = ResolveBorder(openXmlStyleIndex, cellFormat, parentCellFormat, openXmlBorders, fontTable);
                ProtectionInfo protection = ResolveProtection(cellFormat, parentCellFormat);
                if (fill.HasFill || border.HasBorder) visibleOnBlankCells.Add(openXmlStyleIndex);
                map[openXmlStyleIndex] = checked((ushort)cellFormatRecords.Count);
                byte[] payload = BuildXfPayload(numberFormatId, fontIndex, applyFont, fill, alignment, border, protection);
                if (fontTable.ExtendedColors?.TakeProperties() is byte[] properties) {
                    payload[LegacyXlsStyleExtensions.ExtendedFormatFlagOffset] |= LegacyXlsStyleExtensions.ExtendedFormatFlag;
                    extendedProperties.Add(openXmlStyleIndex, properties);
                }
                cellFormatRecords.Add(payload);
            }

            return new LegacyXlsStyleTable(
                map,
                formatRecordsById.OrderBy(pair => pair.Key).Select(pair => pair.Value).ToArray(),
                cellFormatRecords,
                [BuildNormalStylePayload()]) { VisibleOnBlankCells = visibleOnBlankCells, ExtendedProperties = extendedProperties };
        }

        private static List<OfficeXmlNode> ReadStyleCollection(OfficeXmlNode stylesheet, string collection, string element) {
            return StyleChildren(StyleCollection(stylesheet, collection), element).ToList();
        }

        internal static LegacyXlsStyleTable CreateDirectTabular(
            ExcelDocument document,
            LegacyXlsFontTable fontTable,
            uint? dateStyleIndex = null) =>
            Create(document, Array.Empty<ExcelSheet>(), fontTable,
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

                OfficeXmlNode sheetData = LegacyXlsWriter.ReadWorksheetGrid(sheet);
                foreach (OfficeXmlNode row in sheetData.Children(Namespace, "row")) {
                    foreach (OfficeXmlNode cell in row.Children(Namespace, "c")) {
                        if (LegacyXlsWriter.ReadCellStyleIndex(cell) is uint styleIndex) {
                            indexes.Add(styleIndex);
                        }
                    }
                }
            }

            return indexes;
        }

        private static uint? ReadStyleUInt32(uint styleIndex, OfficeXmlNode format, string attribute, OfficeXmlNode parent = default) {
            string? value = format.Attribute(attribute) ?? parent.Attribute(attribute);
            if (value == null) return null;
            uint? parsed = OfficeXmlViewValues.ParseUInt32(value);
            if (parsed == null) OmitStyle($"Native XLS saving cannot parse {attribute} '{value}' for Open XML style index {styleIndex}.");
            return parsed;
        }

        private static OfficeXmlNode ResolveParentCellFormat(
            uint styleIndex, OfficeXmlNode cellFormat, IReadOnlyList<OfficeXmlNode> openXmlCellStyleFormats) {
            if (ReadStyleUInt32(styleIndex, cellFormat, "xfId") is not uint parentIndex || parentIndex >= openXmlCellStyleFormats.Count) {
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

            OmitUnsupportedStyleFacets(openXmlStyleIndex, cellFormat);
            OmitUnsupportedStyleFacets(openXmlStyleIndex, parentCellFormat);

            uint numberFormatId = ReadStyleUInt32(openXmlStyleIndex, cellFormat, "numFmtId", parentCellFormat) ?? 0U;
            customNumberFormats.TryGetValue(numberFormatId, out string? formatCode);
            return ResolveNumberFormatId(openXmlStyleIndex, numberFormatId, formatCode, formatRecordsById);
        }

        private static ushort ResolveNumberFormatId(uint openXmlStyleIndex, uint numberFormatId,
            string? formatCode, Dictionary<ushort, byte[]> formatRecordsById) {
            if (numberFormatId > ushort.MaxValue) {
                OmitStyle($"Native XLS saving supports BIFF8 number format ids up to {ushort.MaxValue}.");
                return 0;
            }

            ushort biffNumberFormatId = checked((ushort)numberFormatId);
            if (biffNumberFormatId == 0 || BiffBuiltInNumberFormat.TryGetCode(biffNumberFormatId, out _)) {
                return biffNumberFormatId;
            }

            if (formatCode == null || string.IsNullOrWhiteSpace(formatCode)) {
                OmitStyle($"Native XLS saving cannot resolve custom number format id {numberFormatId} for Open XML style index {openXmlStyleIndex}.");
                return 0;
            }

            if (!formatRecordsById.TryGetValue(biffNumberFormatId, out byte[]? existingRecord)) {
                formatRecordsById.Add(biffNumberFormatId, BuildFormatPayload(biffNumberFormatId, formatCode));
            } else if (!FormatRecordMatches(existingRecord, biffNumberFormatId, formatCode)) {
                // The first definition of the id is kept.
                OmitStyle($"Native XLS saving encountered conflicting custom number format definitions for id {numberFormatId}.");
            }

            return biffNumberFormatId;
        }

        private static ushort ResolveFontIndex(
            uint openXmlStyleIndex,
            OfficeXmlNode cellFormat,
            OfficeXmlNode parentCellFormat,
            IReadOnlyList<OfficeXmlNode> openXmlFonts,
            LegacyXlsFontTable fontTable) {
            uint? fontIdValue = ReadStyleUInt32(openXmlStyleIndex, cellFormat, "fontId", parentCellFormat);
            if (fontIdValue == null) {
                return 0;
            }

            uint fontId = fontIdValue.Value;
            if (fontId >= openXmlFonts.Count) {
                if (fontId == 0U) {
                    return 0;
                }

                OmitStyle($"Native XLS saving cannot resolve font id {fontId} for Open XML style index {openXmlStyleIndex}.");
                return 0;
            }

            OfficeXmlNode font = openXmlFonts[(int)fontId];
            OmitStyleExtensions(openXmlStyleIndex, font, "font style");
            if (!fontTable.TryGetCellFormatFontIndex(font, out ushort fontIndex, out string? reason)) {
                OmitStyle($"Native XLS saving does not yet support {reason ?? "cell font settings"} for Open XML style index {openXmlStyleIndex}.");
                return 0;
            }

            return fontIndex;
        }

        private static FillInfo ResolveFill(
            uint openXmlStyleIndex,
            OfficeXmlNode cellFormat,
            OfficeXmlNode parentCellFormat,
            IReadOnlyList<OfficeXmlNode> openXmlFills,
            LegacyXlsFontTable fontTable) {
            uint? fillIdValue = ReadStyleUInt32(openXmlStyleIndex, cellFormat, "fillId", parentCellFormat);
            if (fillIdValue == null || fillIdValue.Value == 0U) {
                return FillInfo.None;
            }

            uint fillId = fillIdValue.Value;
            if (fillId >= openXmlFills.Count) {
                OmitStyle($"Native XLS saving cannot resolve fill id {fillId} for Open XML style index {openXmlStyleIndex}.");
                return FillInfo.None;
            }

            OfficeXmlNode fill = openXmlFills[(int)fillId];
            OmitStyleExtensions(openXmlStyleIndex, fill, "fill style");
            OmitMultipleStyleChildren(openXmlStyleIndex, fill, "fill style", "gradient fill", "gradientFill");
            OmitMultipleStyleChildren(openXmlStyleIndex, fill, "fill style", "pattern fill", "patternFill");
            if (StyleCollection(fill, "gradientFill").Exists) {
                OmitStyle($"Native XLS saving does not yet support gradient fills for Open XML style index {openXmlStyleIndex}.");
                return FillInfo.None;
            }

            OfficeXmlNode patternFill = StyleCollection(fill, "patternFill");
            string? patternType = patternFill.Attribute("patternType");
            if (patternType == null || patternType == "none") {
                return FillInfo.None;
            }

            OmitMultipleStyleChildren(openXmlStyleIndex, patternFill, "fill style", "foreground color", "fgColor");
            OmitMultipleStyleChildren(openXmlStyleIndex, patternFill, "fill style", "background color", "bgColor");

            byte pattern = ToFillPatternCode(openXmlStyleIndex, patternType);
            if (pattern == 0) {
                return FillInfo.None;
            }

            OfficeXmlNode foregroundColor = StyleCollection(patternFill, "fgColor");
            OfficeXmlNode backgroundColor = StyleCollection(patternFill, "bgColor");
            if (pattern == 1) {
                if (foregroundColor.IsNone) foregroundColor = backgroundColor;
                if (backgroundColor.IsNone) backgroundColor = foregroundColor;
                if (foregroundColor.IsNone) {
                    return FillInfo.None;
                }
            }

            // A pattern without one of its colors draws it in the automatic color.
            ushort foregroundIndex = foregroundColor.IsNone ? (ushort)0x0040 : ResolveFillColorIndex(openXmlStyleIndex, foregroundColor, "foreground", fontTable);
            ushort backgroundIndex = backgroundColor.IsNone ? (ushort)0x0041 : ResolveFillColorIndex(openXmlStyleIndex, backgroundColor, "background", fontTable);
            return new FillInfo(pattern, foregroundIndex, backgroundIndex);
        }

        private static byte ToFillPatternCode(uint openXmlStyleIndex, string pattern) {
            byte code = FillPatternCode(pattern);
            if (code != 0) return code;
            OmitStyle($"Native XLS saving does not yet support fill pattern '{pattern}' for Open XML style index {openXmlStyleIndex}.");
            return 0;
        }

        /// <summary>Gets the BIFF8 code of a fill pattern, or 0 for one BIFF8 does not have.</summary>
        internal static byte FillPatternCode(string pattern) {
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
            return 0;
        }

        private static ushort ResolveFillColorIndex(
            uint openXmlStyleIndex,
            OfficeXmlNode color,
            string role,
            LegacyXlsFontTable fontTable) {
            // A color BIFF8 can't hold falls back to the system color of its role.
            ushort systemColor = role == "foreground" ? (ushort)0x0040 : (ushort)0x0041;
            ushort property = role == "foreground" ? (ushort)0x0004 : (ushort)0x0005;
            if (!fontTable.TryGetCellFormatColorIndex(color, property, $"cell fill {role}", "colors", out ushort colorIndex, out string? reason)) {
                OmitStyle($"Native XLS saving does not yet support {reason ?? "cell fill colors"} for Open XML style index {openXmlStyleIndex}.");
                return systemColor;
            }

            if (colorIndex == 0x7fff) {
                return systemColor;
            }

            if (colorIndex > 0x007f) {
                OmitStyle($"Native XLS saving does not yet support cell fill {role} color indexes above 0x007F for Open XML style index {openXmlStyleIndex}.");
                return systemColor;
            }

            return colorIndex;
        }

        private static AlignmentInfo ResolveAlignment(uint openXmlStyleIndex, OfficeXmlNode cellFormat, OfficeXmlNode parentCellFormat) {
            OfficeXmlNode direct = StyleCollection(cellFormat, "alignment");
            OfficeXmlNode alignment = direct.Exists ? direct : StyleCollection(parentCellFormat, "alignment");
            if (alignment.IsNone) {
                return AlignmentInfo.None;
            }

            OmitStyleExtensions(openXmlStyleIndex, alignment, "alignment style");
            byte horizontal = ToHorizontalAlignmentCode(openXmlStyleIndex, alignment.Attribute("horizontal"));
            byte vertical = ToVerticalAlignmentCode(openXmlStyleIndex, alignment.Attribute("vertical"));
            bool wrapText = alignment.ReadBooleanAttribute("wrapText") == true;
            byte textRotation = ToTextRotationCode(openXmlStyleIndex, ReadStyleUInt32(openXmlStyleIndex, alignment, "textRotation"));
            byte indent = ToIndentCode(openXmlStyleIndex, ReadStyleUInt32(openXmlStyleIndex, alignment, "indent"));
            bool shrinkToFit = alignment.ReadBooleanAttribute("shrinkToFit") == true;
            byte readingOrder = ToReadingOrderCode(openXmlStyleIndex, ReadStyleUInt32(openXmlStyleIndex, alignment, "readingOrder"));
            bool hasAlignment = cellFormat.ReadBooleanAttribute("applyAlignment") == true
                || alignment.Attribute("horizontal") != null
                || alignment.Attribute("vertical") != null
                || alignment.Attribute("wrapText") != null
                || alignment.Attribute("textRotation") != null
                || alignment.Attribute("indent") != null
                || alignment.Attribute("shrinkToFit") != null
                || alignment.Attribute("readingOrder") != null
                || (direct.IsNone && parentCellFormat.ReadBooleanAttribute("applyAlignment") == true);

            if (!hasAlignment) {
                return AlignmentInfo.None;
            }

            return new AlignmentInfo(horizontal, vertical, wrapText, textRotation, indent, shrinkToFit, readingOrder, hasAlignment);
        }

        private static byte ToHorizontalAlignmentCode(uint openXmlStyleIndex, string? value) {
            if (value == null) return 0;
            if (value == "general") return 0;
            if (value == "left") return 1;
            if (value == "center") return 2;
            if (value == "right") return 3;
            if (value == "fill") return 4;
            if (value == "justify") return 5;
            if (value == "centerContinuous") return 6;
            if (value == "distributed") return 7;
            OmitStyle($"Native XLS saving does not yet support horizontal alignment '{value}' for Open XML style index {openXmlStyleIndex}.");
            return 0;
        }

        private static byte ToVerticalAlignmentCode(uint openXmlStyleIndex, string? value) {
            if (value == null) return 2;
            if (value == "top") return 0;
            if (value == "center") return 1;
            if (value == "bottom") return 2;
            if (value == "justify") return 3;
            if (value == "distributed") return 4;
            OmitStyle($"Native XLS saving does not yet support vertical alignment '{value}' for Open XML style index {openXmlStyleIndex}.");
            return 2;
        }

        private static byte ToTextRotationCode(uint openXmlStyleIndex, uint? value) {
            if (value == null) {
                return 0;
            }

            uint rotation = value.Value;
            if (rotation <= 180 || rotation == 255) {
                return checked((byte)rotation);
            }

            OmitStyle($"Native XLS saving does not yet support text rotation {rotation} for Open XML style index {openXmlStyleIndex}.");
            return 0;
        }

        private static byte ToIndentCode(uint openXmlStyleIndex, uint? value) {
            if (value == null) {
                return 0;
            }

            uint indent = value.Value;
            if (indent <= 15) {
                return checked((byte)indent);
            }

            OmitStyle($"Native XLS saving supports BIFF8 indentation levels up to 15; Open XML style index {openXmlStyleIndex} uses {indent}.");
            return 15;
        }

        private static byte ToReadingOrderCode(uint openXmlStyleIndex, uint? value) {
            if (value == null) {
                return 0;
            }

            uint readingOrder = value.Value;
            if (readingOrder <= 2) {
                return checked((byte)readingOrder);
            }

            OmitStyle($"Native XLS saving does not yet support reading order {readingOrder} for Open XML style index {openXmlStyleIndex}.");
            return 0;
        }

        /// <summary>
        /// Leaves out the part of a cell style BIFF8 can't hold, or refuses it outside a save that collects its loss. The
        /// cells keep the rest of the style; the part left out takes its default.
        /// </summary>
        private static void OmitStyle(string message) =>
            LegacyXlsWriter.OmitOrRefuse(LegacyXlsWritePreflight.Codes.Style, null, message);

        private static void OmitUnsupportedStyleFacets(uint openXmlStyleIndex, OfficeXmlNode cellFormat) {
            if (cellFormat.IsNone) {
                return;
            }

            OmitStyleExtensions(openXmlStyleIndex, cellFormat, "cell-format style");
            OmitMultipleStyleChildren(openXmlStyleIndex, cellFormat, "cell-format style", "alignment", "alignment");
            OmitMultipleStyleChildren(openXmlStyleIndex, cellFormat, "cell-format style", "protection", "protection");
        }

        private static void OmitStyleExtensions(uint openXmlStyleIndex, OfficeXmlNode element, string subject) {
            if (StyleCollection(element, "extLst").Exists) {
                OmitStyle($"Native XLS saving does not yet support {subject} extension payloads for Open XML style index {openXmlStyleIndex}.");
            }
        }

        /// <summary>Only the first of duplicate style elements is written.</summary>
        private static void OmitMultipleStyleChildren(uint openXmlStyleIndex, OfficeXmlNode element, string subject, string elementName, string localName) {
            if (StyleChildren(element, localName).Skip(1).Any()) {
                OmitStyle($"Native XLS saving does not yet support {subject} with duplicate {elementName} elements for Open XML style index {openXmlStyleIndex}.");
            }
        }

        private static ProtectionInfo ResolveProtection(OfficeXmlNode cellFormat, OfficeXmlNode parentCellFormat) {
            OfficeXmlNode direct = StyleCollection(cellFormat, "protection");
            OfficeXmlNode protection = direct.Exists ? direct : StyleCollection(parentCellFormat, "protection");
            bool quotePrefix = cellFormat.ReadBooleanAttribute("quotePrefix")
                ?? parentCellFormat.ReadBooleanAttribute("quotePrefix")
                ?? false;
            bool hasProtection = cellFormat.ReadBooleanAttribute("applyProtection") == true
                || protection.Exists
                || (direct.IsNone && parentCellFormat.ReadBooleanAttribute("applyProtection") == true);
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
            uint? borderIdValue = ReadStyleUInt32(openXmlStyleIndex, cellFormat, "borderId", parentCellFormat);
            if (borderIdValue == null || borderIdValue.Value == 0U) {
                return BorderInfo.None;
            }

            uint borderId = borderIdValue.Value;
            if (borderId >= openXmlBorders.Count) {
                OmitStyle($"Native XLS saving cannot resolve border id {borderId} for Open XML style index {openXmlStyleIndex}.");
                return BorderInfo.None;
            }

            OfficeXmlNode border = openXmlBorders[(int)borderId];
            OmitStyleExtensions(openXmlStyleIndex, border, "border style");
            OmitMultipleStyleChildren(openXmlStyleIndex, border, "border style", "left border", "left");
            OmitMultipleStyleChildren(openXmlStyleIndex, border, "border style", "right border", "right");
            OmitMultipleStyleChildren(openXmlStyleIndex, border, "border style", "top border", "top");
            OmitMultipleStyleChildren(openXmlStyleIndex, border, "border style", "bottom border", "bottom");
            OmitMultipleStyleChildren(openXmlStyleIndex, border, "border style", "diagonal border", "diagonal");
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

            OmitMultipleStyleChildren(openXmlStyleIndex, side, $"border {role} side", "color", "color");
            OfficeXmlNode color = StyleCollection(side, "color");
            ushort property = role switch { "top" => 0x0007, "bottom" => 0x0008, "left" => 0x0009, "right" => 0x000a, _ => 0x000b };
            if (!fontTable.TryGetCellFormatColorIndex(color, property, $"cell border {role}", "colors", out ushort colorIndex, out string? reason)) {
                // The border keeps its line with the automatic color.
                OmitStyle($"Native XLS saving does not yet support {reason ?? "cell border colors"} for Open XML style index {openXmlStyleIndex}.");
                colorIndex = 0x0040;
            }

            if (colorIndex == 0x7fff) {
                colorIndex = 0x0040;
            }

            if (colorIndex > 0x007f) {
                OmitStyle($"Native XLS saving does not yet support cell border {role} color indexes above 0x007F for Open XML style index {openXmlStyleIndex}.");
                colorIndex = 0x0040;
            }

            return new BorderSideInfo(style, colorIndex);
        }

        private static byte ToBorderStyleCode(uint openXmlStyleIndex, string? value, string role) {
            if (BorderStyleCode(value) is byte code) return code;
            OmitStyle($"Native XLS saving does not yet support {role} border style '{value}' for Open XML style index {openXmlStyleIndex}.");
            return 0;
        }

        /// <summary>Gets the BIFF8 code of a border style, or null for one BIFF8 does not have.</summary>
        internal static byte? BorderStyleCode(string? value) {
            if (value == null || value == "none") return 0;
            if (value == "thin") return 1;
            if (value == "medium") return 2;
            if (value == "dashed") return 3;
            if (value == "dotted") return 4;
            if (value == "thick") return 5;
            if (value == "double") return 6;
            if (value == "hair") return 7;
            if (value == "mediumDashed") return 8;
            if (value == "dashDot") return 9;
            if (value == "mediumDashDot") return 10;
            if (value == "dashDotDot") return 11;
            if (value == "mediumDashDotDot") return 12;
            if (value == "slantDashDot") return 13;
            return null;
        }

        private static byte[] BuildFormatPayload(ushort formatId, string formatCode) {
            byte[] formatBytes = EncodeUnicodeString(formatCode, out byte flags);
            if (formatCode.Length > ushort.MaxValue || 5L + formatBytes.Length > ushort.MaxValue) {
                throw OfficeBinaryWriteRefusal.Unwritable($"Native XLS saving does not yet support custom number format lengths outside BIFF8 limits for format id {formatId}.");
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

        private static bool FormatRecordMatches(byte[] record, ushort formatId, string formatCode) {
            byte[] expected = BuildFormatPayload(formatId, formatCode);
            return record.SequenceEqual(expected);
        }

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
