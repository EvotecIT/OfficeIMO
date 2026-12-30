using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Excel.Xlsb.Biff12;
using OfficeIMO.Excel.Xlsb.Model;
using OfficeIMO.Excel.Xlsb.Projection;
using OfficeIMO.Excel.Xlsb.Write;

namespace OfficeIMO.Excel.Xlsb.Styles {
    /// <summary>
    /// The style content that cells don't index directly: the workbook palette (COLORPALETTE) and custom table styles
    /// (TABLESTYLES), both from the Styles part grammar (MS-XLSB 2.1.7.50).
    /// </summary>
    internal static class XlsbStyleExtrasCodec {
        internal const int BrtBeginTableStyles = 508;
        internal const int BrtEndTableStyles = 509;
        internal const int BrtBeginColorPalette = 473;
        internal const int BrtEndColorPalette = 474;
        private const int BrtACBegin = 37, BrtACEnd = 38, BrtUid = 3072;
        private const int BrtBeginTableStyle = 510;
        private const int BrtEndTableStyle = 511;
        private const int BrtTableStyleElement = 512;
        private const int BrtIndexedColor = 475;
        private const int BrtBeginIndexedColors = 565;
        private const int BrtEndIndexedColors = 566;
        private const int BrtBeginMruColors = 569;
        private const int BrtEndMruColors = 570;
        private const int BrtMruColor = 572;
        private const int Spreadsheet = OfficeXmlNamespaces.SpreadsheetML;
        private const int PaletteSize = 64;
        private const int MaximumRecentColors = 10;
        private const uint NoDxf = 0xFFFFFFFFU;

        // TSEType (MS-XLSB 2.5.150) values for ST_TableStyleType, in code order.
        private static readonly string[] ElementTypes = {
            "wholeTable", "headerRow", "totalRow", "firstColumn", "lastColumn", "firstRowStripe", "secondRowStripe",
            "firstColumnStripe", "secondColumnStripe", "firstHeaderCell", "lastHeaderCell", "firstTotalCell", "lastTotalCell",
            "firstSubtotalColumn", "secondSubtotalColumn", "thirdSubtotalColumn", "firstSubtotalRow", "secondSubtotalRow",
            "thirdSubtotalRow", "blankRow", "firstColumnSubheading", "secondColumnSubheading", "thirdColumnSubheading",
            "firstRowSubheading", "secondRowSubheading", "thirdRowSubheading", "pageFieldLabels", "pageFieldValues"
        };

        internal static void WriteTableStyles(Stream output, OfficeXmlNode styles, int differentialFormatCount) {
            OfficeXmlNode[] items = ExcelStylesheet.StyleChildren(styles, "tableStyle").ToArray();
            if (styles.Exists && ExcelStylesheet.EffectiveStyleChildren(styles).Count() != items.Length) {
                throw new NotSupportedException("Native XLSB generation found unsupported content in the table style collection.");
            }
            using (var payload = new MemoryStream()) {
                XlsbPayloadWriter.WriteUInt32(payload, checked((uint)items.Length));
                XlsbPayloadWriter.WriteNullableWideString(payload, ValidName(styles.Attribute("defaultTableStyle") ?? "TableStyleMedium2", "default table style"));
                XlsbPayloadWriter.WriteNullableWideString(payload, ValidName(styles.Attribute("defaultPivotStyle") ?? "PivotStyleLight16", "default pivot style"));
                XlsbRecordWriter.Write(output, BrtBeginTableStyles, payload.ToArray());
            }
            foreach (OfficeXmlNode item in items) WriteTableStyle(output, item, differentialFormatCount);
            XlsbRecordWriter.Write(output, BrtEndTableStyles);
        }

        private static void WriteTableStyle(Stream output, OfficeXmlNode style, int differentialFormatCount) {
            string name = ValidName(style.Attribute("name") ?? string.Empty, "table style");
            if (name.Length == 0 || XlsbWorkbookMarkup.UnsupportedAttribute(style, new[] { "name", "pivot", "table", "count" }) != null) {
                throw new NotSupportedException($"Native XLSB generation cannot encode table style '{name}'.");
            }
            OfficeXmlNode[] elements = ExcelStylesheet.EffectiveStyleChildren(style).ToArray();
            var seen = new HashSet<int>();
            using (var payload = new MemoryStream()) {
                ushort flags = (ushort)((XlsbWorkbookMarkup.ReadBoolean(style, "pivot") ?? true ? 0x02 : 0)
                    | (XlsbWorkbookMarkup.ReadBoolean(style, "table") ?? true ? 0x04 : 0));
                XlsbPayloadWriter.WriteUInt16(payload, flags);
                // The count of a slicer or timeline style includes the elements that the extension of the style holds.
                uint count = (flags & 0x06) == 0 && XlsbWorkbookMarkup.ReadUInt32(style, "count") is { } total && total > elements.Length && total <= ElementTypes.Length ? total : (uint)elements.Length;
                XlsbPayloadWriter.WriteUInt32(payload, count);
                XlsbPayloadWriter.WriteNullableWideString(payload, name);
                XlsbRecordWriter.Write(output, BrtBeginTableStyle, payload.ToArray());
            }
            foreach (OfficeXmlNode element in elements) {
                int type = Array.IndexOf(ElementTypes, element.Attribute("type"));
                uint size = XlsbWorkbookMarkup.ReadUInt32(element, "size") ?? 1U;
                uint format = XlsbWorkbookMarkup.ReadUInt32(element, "dxfId") ?? NoDxf;
                if (!element.Is(Spreadsheet, "tableStyleElement") || element.FirstChild.Exists || type < 0 || !seen.Add(type)
                    || size < 1U || size > 9U || format != NoDxf && format >= differentialFormatCount
                    || XlsbWorkbookMarkup.UnsupportedAttribute(element, new[] { "type", "size", "dxfId" }) != null) {
                    throw new NotSupportedException($"Native XLSB generation cannot encode an element of table style '{name}'.");
                }
                using var payload = new MemoryStream(12);
                XlsbPayloadWriter.WriteUInt32(payload, (uint)type);
                XlsbPayloadWriter.WriteUInt32(payload, size);
                XlsbPayloadWriter.WriteUInt32(payload, format);
                XlsbRecordWriter.Write(output, BrtTableStyleElement, payload.ToArray());
            }
            XlsbRecordWriter.Write(output, BrtEndTableStyle);
        }

        internal static void WriteColors(Stream output, OfficeXmlNode colors) {
            if (colors.IsNone) return;
            OfficeXmlNode[] children = ExcelStylesheet.EffectiveStyleChildren(colors).ToArray();
            if (children.Any(child => !child.Is(Spreadsheet, "indexedColors") && !child.Is(Spreadsheet, "mruColors"))) {
                throw new NotSupportedException("Native XLSB generation found unsupported content in the workbook colors.");
            }
            OfficeXmlNode[] indexed = ExcelStylesheet.StyleChildren(children.FirstOrDefault(child => child.LocalName == "indexedColors"), "rgbColor").ToArray();
            OfficeXmlNode[] recent = ExcelStylesheet.StyleChildren(children.FirstOrDefault(child => child.LocalName == "mruColors"), "color").Take(MaximumRecentColors).ToArray();
            if (indexed.Length > PaletteSize) {
                throw new NotSupportedException($"Native XLSB generation supports at most {PaletteSize} indexed colors.");
            }
            if (indexed.Length == 0 && recent.Length == 0) return;

            XlsbRecordWriter.Write(output, BrtBeginColorPalette);
            if (indexed.Length != 0) {
                XlsbRecordWriter.Write(output, BrtBeginIndexedColors);
                // The native palette always has 64 entries, so a shorter one continues with the default colors it leaves alone.
                for (int index = 0; index < PaletteSize; index++) {
                    uint color = ParseColor(index < indexed.Length ? indexed[index].Attribute("rgb")
                        : Utilities.ExcelThemeColorResolver.ResolveDefaultIndexedColor((uint)index));
                    XlsbRecordWriter.Write(output, BrtIndexedColor, new byte[] { (byte)(color >> 16), (byte)(color >> 8), (byte)color, 0 });
                }
                XlsbRecordWriter.Write(output, BrtEndIndexedColors);
            }
            if (recent.Length != 0) {
                XlsbRecordWriter.Write(output, BrtBeginMruColors);
                foreach (OfficeXmlNode item in recent) {
                    using var color = new MemoryStream(8);
                    XlsbStylesheetPartWriter.WriteColor(color, item);
                    XlsbRecordWriter.Write(output, BrtMruColor, color.ToArray());
                }
                XlsbRecordWriter.Write(output, BrtEndMruColors);
            }
            XlsbRecordWriter.Write(output, BrtEndColorPalette);
        }

        /// <summary>Reads a complete TABLESTYLES block into its SpreadsheetML element, or returns None when it holds anything else.</summary>
        internal static OfficeXmlNode ReadTableStyles(IReadOnlyList<XlsbRecord> records, XlsbImportOptions options) {
            OfficeXmlNode styles = CreateElement("tableStyles");
            var cursor = new XlsbBinaryCursor(records[0].Data);
            uint declared = cursor.ReadUInt32();
            string? table = ReadName(cursor, options), pivot = ReadName(cursor, options);
            if (cursor.Remaining != 0) return OfficeXmlNode.None;
            styles.SetUInt32Attribute("count", declared);
            if (table != null) styles.SetAttribute("defaultTableStyle", table);
            if (pivot != null) styles.SetAttribute("defaultPivotStyle", pivot);
            OfficeXmlNode style = default;
            for (int index = 1; index < records.Count - 1; index++) {
                cursor = new XlsbBinaryCursor(records[index].Data);
                switch (records[index].Type) {
                    case BrtACBegin when style.IsNone && index + 2 < records.Count && records[index + 1].Type == BrtUid && records[index + 2].Type == BrtACEnd:
                        index += 2; // the revision id of the style, which the model doesn't have
                        break;
                    case BrtBeginTableStyle when style.IsNone: {
                        ushort flags = cursor.ReadUInt16();
                        uint count = cursor.ReadUInt32();
                        string? name = ReadName(cursor, options);
                        if (string.IsNullOrEmpty(name) || cursor.Remaining != 0) return OfficeXmlNode.None;
                        style = XlsbWorksheetMarkup.Append(styles, "tableStyle");
                        style.SetAttribute("name", name);
                        if ((flags & 0x02) == 0) style.SetBooleanAttribute("pivot", false);
                        if ((flags & 0x04) == 0) style.SetBooleanAttribute("table", false);
                        style.SetUInt32Attribute("count", count);
                        break;
                    }
                    case BrtTableStyleElement when style.Exists: {
                        uint type = cursor.ReadUInt32(), size = cursor.ReadUInt32(), format = cursor.ReadUInt32();
                        if (type >= ElementTypes.Length || cursor.Remaining != 0) return OfficeXmlNode.None;
                        OfficeXmlNode element = XlsbWorksheetMarkup.Append(style, "tableStyleElement");
                        element.SetAttribute("type", ElementTypes[type]);
                        if (type is >= 5 and <= 8 && size is > 1 and <= 9) element.SetUInt32Attribute("size", size);
                        if (format != NoDxf) element.SetUInt32Attribute("dxfId", format);
                        break;
                    }
                    case BrtEndTableStyle when style.Exists:
                        style = default;
                        break;
                    default:
                        return OfficeXmlNode.None;
                }
            }
            return style.IsNone && styles.Children().Count == declared ? styles : OfficeXmlNode.None;
        }

        /// <summary>Reads a complete COLORPALETTE block into its SpreadsheetML element, or returns None when it holds anything else.</summary>
        internal static OfficeXmlNode ReadColors(IReadOnlyList<XlsbRecord> records) {
            OfficeXmlNode colors = CreateElement("colors");
            OfficeXmlNode collection = default;
            for (int index = 1; index < records.Count - 1; index++) {
                byte[] data = records[index].Data;
                switch (records[index].Type) {
                    case BrtBeginIndexedColors when collection.IsNone:
                        collection = XlsbWorksheetMarkup.Append(colors, "indexedColors");
                        break;
                    case BrtBeginMruColors when collection.IsNone:
                        collection = XlsbWorksheetMarkup.Append(colors, "mruColors");
                        break;
                    case BrtIndexedColor when collection.LocalName == "indexedColors" && data.Length == 4:
                        XlsbWorksheetMarkup.Append(collection, "rgbColor").SetAttribute("rgb", $"FF{data[0]:X2}{data[1]:X2}{data[2]:X2}");
                        break;
                    case BrtMruColor when collection.LocalName == "mruColors" && data.Length == 8:
                        XlsbStylesheetMarkup.WriteColor(XlsbWorksheetMarkup.Append(collection, "color"), XlsbStylesheetReader.ReadColor(new XlsbBinaryCursor(data)));
                        break;
                    case BrtEndIndexedColors when collection.LocalName == "indexedColors":
                    case BrtEndMruColors when collection.LocalName == "mruColors":
                        collection = default;
                        break;
                    default:
                        return OfficeXmlNode.None;
                }
            }
            return collection.IsNone && colors.FirstChild.Exists ? colors : OfficeXmlNode.None;
        }

        private static OfficeXmlNode CreateElement(string name) {
            OfficeXmlTree tree = OfficeXmlTree.Create(new OfficeXmlNamespaces.Table(), Spreadsheet, name);
            return new OfficeXmlNode(tree, tree.Root);
        }

        private static string? ReadName(XlsbBinaryCursor cursor, XlsbImportOptions options) {
            uint count = cursor.ReadUInt32();
            if (count == uint.MaxValue) return null;
            if (count > 255U) throw new InvalidDataException("An XLSB table style name is longer than 255 characters.");
            if (count > options.MaxStringCharacters) {
                throw XlsbBinaryCursor.StringLimit(count, options.MaxStringCharacters, nameof(options.MaxStringCharacters));
            }
            return Encoding.Unicode.GetString(cursor.ReadBytes((int)count * 2));
        }

        private static string ValidName(string value, string description) => value.Length <= 255 ? value
            : throw new NotSupportedException($"Native XLSB generation found a {description} name longer than 255 characters.");

        private static uint ParseColor(string? value) {
            if (value is { Length: 6 or 8 } && uint.TryParse(value, System.Globalization.NumberStyles.HexNumber,
                System.Globalization.CultureInfo.InvariantCulture, out uint color)) return color;
            throw new NotSupportedException($"Native XLSB generation cannot encode workbook color '{value}'.");
        }
    }
}
