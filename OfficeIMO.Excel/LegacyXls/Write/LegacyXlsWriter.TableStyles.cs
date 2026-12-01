using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.OpenXml.Internal;
using System.Text;

namespace OfficeIMO.Excel.LegacyXls.Write {
    internal static partial class LegacyXlsWriter {
        private const uint LegacyXlsBuiltInTableStyleCount = 144;

        internal static bool SupportsWorkbookTableStyles(OfficeXmlNode stylesheet, out string? reason) {
            reason = null;
            OfficeXmlNode tableStyles = ExcelStylesheet.StyleCollection(stylesheet, "tableStyles");
            if (tableStyles.IsNone) {
                return true;
            }

            OfficeXmlNode.ChildList customStyles = tableStyles.Children(ViewNamespace, "tableStyle");
            if (tableStyles.Children().Count != customStyles.Count
                || ExcelBinaryMarkup.HasCommentsOrProcessingInstructions(tableStyles)) {
                reason = "table styles";
                return false;
            }

            if (customStyles.Count != 0) {
                reason = "custom table styles";
                return false;
            }

            if (!IsSupportedTableStyleNameLength(tableStyles.Attribute("defaultTableStyle"))
                || !IsSupportedTableStyleNameLength(tableStyles.Attribute("defaultPivotStyle"))) {
                reason = "table style name lengths outside BIFF8 limits";
                return false;
            }

            if (tableStyles.Attribute("count") is string count
                && (OfficeXmlViewValues.ParseUInt32(count) is not uint declaredCount || declaredCount != customStyles.Count)) {
                reason = "custom table style counts outside native subset";
                return false;
            }

            return true;
        }

        private static IReadOnlyList<TableStyleRecord> CreateTableStyleRecords(OfficeXmlNode stylesheet) {
            OfficeXmlNode tableStyles = ExcelStylesheet.StyleCollection(stylesheet, "tableStyles");
            if (tableStyles.IsNone) {
                return Array.Empty<TableStyleRecord>();
            }

            string? defaultTableStyle = NormalizeTableStyleName(tableStyles.Attribute("defaultTableStyle"));
            string? defaultPivotStyle = NormalizeTableStyleName(tableStyles.Attribute("defaultPivotStyle"));
            OfficeXmlNode.ChildList customStyles = tableStyles.Children(ViewNamespace, "tableStyle");
            if (defaultTableStyle == null && defaultPivotStyle == null && customStyles.Count == 0) {
                return Array.Empty<TableStyleRecord>();
            }

            var records = new List<TableStyleRecord>(1 + customStyles.Count);
            records.Add(new TableStyleRecord(0x088e, CreateTableStylesPayload(defaultTableStyle, defaultPivotStyle, customStyles.Count)));

            foreach (OfficeXmlNode customStyle in customStyles) {
                OfficeXmlNode.ChildList elements = customStyle.Children(ViewNamespace, "tableStyleElement");
                records.Add(new TableStyleRecord(0x088f, CreateTableStylePayload(customStyle, elements.Count)));
                foreach (OfficeXmlNode element in elements) {
                    records.Add(new TableStyleRecord(0x0890, CreateTableStyleElementPayload(element)));
                }
            }

            return records;
        }

        private static byte[] CreateTableStylesPayload(string? defaultTableStyle, string? defaultPivotStyle, int customStyleCount) {
            using var stream = new MemoryStream();
            WriteUInt16(stream, 0x088e);
            WriteUInt16(stream, 0);
            WriteUInt32(stream, 0);
            WriteUInt32(stream, 0);
            WriteUInt32(stream, checked(LegacyXlsBuiltInTableStyleCount + (uint)customStyleCount));
            WriteUInt16(stream, checked((ushort)(defaultTableStyle?.Length ?? 0)));
            WriteUInt16(stream, checked((ushort)(defaultPivotStyle?.Length ?? 0)));
            WriteUnicodeCharacters(stream, defaultTableStyle);
            WriteUnicodeCharacters(stream, defaultPivotStyle);
            return stream.ToArray();
        }

        private static byte[] CreateTableStylePayload(OfficeXmlNode tableStyle, int elementCount) {
            using var stream = new MemoryStream();
            WriteFutureRecordHeader(stream, 0x088f);
            ushort flags = 0;
            if (tableStyle.BooleanAttribute("pivot") == true) {
                flags |= 0x0002;
            }

            if (tableStyle.BooleanAttribute("table") == true) {
                flags |= 0x0004;
            }

            WriteUInt16(stream, flags);
            WriteUInt32(stream, checked((uint)elementCount));
            string name = tableStyle.Attribute("name")!;
            WriteUInt16(stream, checked((ushort)name.Length));
            WriteUnicodeCharacters(stream, name);
            return stream.ToArray();
        }

        private static byte[] CreateTableStyleElementPayload(OfficeXmlNode element) {
            using var stream = new MemoryStream();
            WriteFutureRecordHeader(stream, 0x0890);
            if (!TryGetBiffTableStyleElementType(element.Attribute("type") ?? string.Empty, out uint elementType)) {
                throw new NotSupportedException("The table style element type is outside the native XLS subset.");
            }

            WriteUInt32(stream, elementType);
            WriteUInt32(stream, element.UInt32Attribute("size") ?? 0U);
            WriteUInt32(stream, element.UInt32Attribute("dxfId") ?? 0U);
            return stream.ToArray();
        }

        private static void WriteFutureRecordHeader(Stream stream, ushort recordType) {
            WriteUInt16(stream, recordType);
            WriteUInt16(stream, 0);
            WriteUInt32(stream, 0);
            WriteUInt32(stream, 0);
        }

        private static bool TryGetBiffTableStyleElementType(string value, out uint elementType) {
            switch (value) {
                case "wholeTable":
                case "WholeTable":
                    elementType = 0x00000000;
                    return true;
                case "headerRow":
                case "HeaderRow":
                    elementType = 0x00000001;
                    return true;
                case "totalRow":
                case "TotalRow":
                    elementType = 0x00000002;
                    return true;
                case "firstColumn":
                case "FirstColumn":
                    elementType = 0x00000003;
                    return true;
                case "lastColumn":
                case "LastColumn":
                    elementType = 0x00000004;
                    return true;
                case "firstRowStripe":
                case "FirstRowStripe":
                    elementType = 0x00000005;
                    return true;
                case "secondRowStripe":
                case "SecondRowStripe":
                    elementType = 0x00000006;
                    return true;
                case "firstColumnStripe":
                case "FirstColumnStripe":
                    elementType = 0x00000007;
                    return true;
                case "secondColumnStripe":
                case "SecondColumnStripe":
                    elementType = 0x00000008;
                    return true;
                case "firstHeaderCell":
                case "FirstHeaderCell":
                    elementType = 0x00000009;
                    return true;
                case "lastHeaderCell":
                case "LastHeaderCell":
                    elementType = 0x0000000A;
                    return true;
                case "firstTotalCell":
                case "FirstTotalCell":
                    elementType = 0x0000000B;
                    return true;
                case "lastTotalCell":
                case "LastTotalCell":
                    elementType = 0x0000000C;
                    return true;
                case "firstSubtotalColumn":
                case "FirstSubtotalColumn":
                    elementType = 0x0000000D;
                    return true;
                case "secondSubtotalColumn":
                case "SecondSubtotalColumn":
                    elementType = 0x0000000E;
                    return true;
                case "thirdSubtotalColumn":
                case "ThirdSubtotalColumn":
                    elementType = 0x0000000F;
                    return true;
                case "firstSubtotalRow":
                case "FirstSubtotalRow":
                    elementType = 0x00000010;
                    return true;
                case "secondSubtotalRow":
                case "SecondSubtotalRow":
                    elementType = 0x00000011;
                    return true;
                case "thirdSubtotalRow":
                case "ThirdSubtotalRow":
                    elementType = 0x00000012;
                    return true;
                case "blankRow":
                case "BlankRow":
                    elementType = 0x00000013;
                    return true;
                case "firstColumnSubheading":
                case "FirstColumnSubheading":
                    elementType = 0x00000014;
                    return true;
                case "secondColumnSubheading":
                case "SecondColumnSubheading":
                    elementType = 0x00000015;
                    return true;
                case "thirdColumnSubheading":
                case "ThirdColumnSubheading":
                    elementType = 0x00000016;
                    return true;
                case "firstRowSubheading":
                case "FirstRowSubheading":
                    elementType = 0x00000017;
                    return true;
                case "secondRowSubheading":
                case "SecondRowSubheading":
                    elementType = 0x00000018;
                    return true;
                case "thirdRowSubheading":
                case "ThirdRowSubheading":
                    elementType = 0x00000019;
                    return true;
                case "pageFieldLabels":
                case "PageFieldLabels":
                    elementType = 0x0000001A;
                    return true;
                case "pageFieldValues":
                case "PageFieldValues":
                    elementType = 0x0000001B;
                    return true;
                default:
                    elementType = 0;
                    return false;
            }
        }

        private static string? NormalizeTableStyleName(string? value) {
            return string.IsNullOrEmpty(value) ? null : value;
        }

        private static bool IsSupportedTableStyleNameLength(string? value) {
            if (string.IsNullOrEmpty(value)) {
                return true;
            }

            long payloadLength = 20L + (long)value!.Length * 2L;
            return value.Length <= ushort.MaxValue && payloadLength <= ushort.MaxValue;
        }

        private static void WriteUnicodeCharacters(Stream stream, string? value) {
            if (string.IsNullOrEmpty(value)) {
                return;
            }

            byte[] bytes = Encoding.Unicode.GetBytes(value!);
            stream.Write(bytes, 0, bytes.Length);
        }

        private readonly struct TableStyleRecord {
            internal TableStyleRecord(ushort recordType, byte[] payload) {
                RecordType = recordType;
                Payload = payload;
            }

            internal ushort RecordType { get; }

            internal byte[] Payload { get; }
        }
    }
}
