using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Excel.OpenXml;

namespace OfficeIMO.Excel.LegacyXls.Write {
    internal static class LegacyXlsIgnoredErrorWriter {
        private const ushort FeatHdrRecordType = 0x0867;
        private const ushort FeatRecordType = 0x0868;
        private const ushort IsfIgnoredErrors = 0x0003;

        internal static bool SupportsWorksheetIgnoredErrors(ExcelSheet sheet, out string? reason) {
            reason = null;
            OfficeXmlNode ignoredErrors = GetWorksheetIgnoredErrorsCollection(sheet);
            if (ignoredErrors.IsNone) {
                return true;
            }

            if (!SupportsIgnoredErrorsCollection(ignoredErrors)) {
                reason = "ignored errors with unsupported metadata";
                return false;
            }

            foreach (OfficeXmlNode ignoredError in ignoredErrors.Children(OfficeXmlNamespaces.SpreadsheetML, "ignoredError")) {
                if (!TryCreateIgnoredError(ignoredError, out _, out reason)) {
                    return false;
                }
            }

            return true;
        }

        internal static bool TryCreateHeaderPayload(ExcelSheet sheet, out byte[]? payload) {
            payload = null;
            if (GetWorksheetIgnoredErrors(sheet).Count == 0) {
                return false;
            }

            payload = BuildHeaderPayload();
            return true;
        }

        internal static IReadOnlyList<byte[]> CreateIgnoredErrorPayloads(ExcelSheet sheet) {
            var payloads = new List<byte[]>();
            foreach (OfficeXmlNode ignoredError in GetWorksheetIgnoredErrors(sheet)) {
                if (TryCreateIgnoredError(ignoredError, out IgnoredErrorFeature? feature, out _)) {
                    payloads.Add(BuildPayload(feature!));
                }
            }

            return payloads;
        }

        private static OfficeXmlNode.ChildList GetWorksheetIgnoredErrors(ExcelSheet sheet) {
            OfficeXmlNode ignoredErrors = GetWorksheetIgnoredErrorsCollection(sheet);
            return ignoredErrors.Children(OfficeXmlNamespaces.SpreadsheetML, "ignoredError");
        }

        private static OfficeXmlNode GetWorksheetIgnoredErrorsCollection(ExcelSheet sheet) {
            return ExcelPartRef.Worksheet(sheet).Root.Child(OfficeXmlNamespaces.SpreadsheetML, "ignoredErrors");
        }

        private static bool TryCreateIgnoredError(OfficeXmlNode ignoredError, out IgnoredErrorFeature? feature, out string? reason) {
            feature = null;
            reason = null;

            if (ignoredError.FirstChild.Exists) {
                reason = "ignored errors with extension metadata";
                return false;
            }

            if (!SupportsKnownAttributes(ignoredError)) {
                reason = "ignored errors with unsupported metadata";
                return false;
            }

            if (ReadFlag(ignoredError, "calculatedColumn")) {
                reason = "ignored calculated-column errors";
                return false;
            }

            if (!TryParseRanges(ignoredError.Attribute("sqref"), out IReadOnlyList<CellRange> ranges, out reason)) {
                return false;
            }

            uint flags = BuildFlags(ignoredError);
            if (flags == 0) {
                reason = "ignored errors without supported error flags";
                return false;
            }

            feature = new IgnoredErrorFeature(ranges, flags);
            return true;
        }

        private static bool SupportsIgnoredErrorsCollection(OfficeXmlNode ignoredErrors) {
            if (ignoredErrors.Children().Count != ignoredErrors.Children(OfficeXmlNamespaces.SpreadsheetML, "ignoredError").Count
                || ExcelBinaryWorksheetMarkup.HasCommentsOrProcessingInstructions(ignoredErrors)) {
                return false;
            }

            foreach (OfficeXmlAttribute attribute in ignoredErrors.Attributes()) {
                if (!string.IsNullOrEmpty(attribute.NamespaceUri)) {
                    return false;
                }

                if (!string.Equals(attribute.LocalName, "count", StringComparison.Ordinal)) {
                    return false;
                }
            }

            return true;
        }

        private static bool SupportsKnownAttributes(OfficeXmlNode element) {
            foreach (OfficeXmlAttribute attribute in element.Attributes()) {
                if (!string.IsNullOrEmpty(attribute.NamespaceUri)) {
                    return false;
                }

                switch (attribute.LocalName) {
                    case "sqref":
                    case "evalError":
                    case "twoDigitTextYear":
                    case "numberStoredAsText":
                    case "formula":
                    case "formulaRange":
                    case "unlockedFormula":
                    case "emptyCellReference":
                    case "listDataValidation":
                    case "calculatedColumn":
                        break;
                    default:
                        return false;
                }
            }

            return true;
        }

        private static bool TryParseRanges(string? sequenceOfReferences, out IReadOnlyList<CellRange> ranges, out string? reason) {
            ranges = Array.Empty<CellRange>();
            reason = null;
            if (string.IsNullOrWhiteSpace(sequenceOfReferences)) {
                reason = "ignored errors without references";
                return false;
            }

            string[] parts = sequenceOfReferences!.Split(new[] { ' ', '\t', '\r', '\n' }, StringSplitOptions.RemoveEmptyEntries);
            if (parts.Length == 0 || parts.Length > 1027) {
                reason = "ignored error reference counts outside BIFF8 limits";
                return false;
            }

            var parsed = new List<CellRange>(parts.Length);
            foreach (string part in parts) {
                string reference = part.Replace("$", string.Empty);
                if (!TryParseReference(reference, out int firstRow, out int firstColumn, out int lastRow, out int lastColumn)) {
                    reason = "ignored error references";
                    return false;
                }

                if (firstRow < 1 || firstColumn < 1 || lastRow > 65536 || lastColumn > 256) {
                    reason = "ignored error references outside BIFF8 worksheet limits";
                    return false;
                }

                parsed.Add(new CellRange(
                    checked((ushort)(firstRow - 1)),
                    checked((ushort)(lastRow - 1)),
                    checked((ushort)(firstColumn - 1)),
                    checked((ushort)(lastColumn - 1))));
            }

            ranges = parsed;
            return true;
        }

        private static bool TryParseReference(string reference, out int firstRow, out int firstColumn, out int lastRow, out int lastColumn) {
            if (ExcelA1.TryParseRange(reference, out firstRow, out firstColumn, out lastRow, out lastColumn)) {
                return true;
            }

            (int row, int column) = ExcelA1.ParseCellRef(reference);
            if (row <= 0 || column <= 0) {
                firstRow = firstColumn = lastRow = lastColumn = 0;
                return false;
            }

            firstRow = lastRow = row;
            firstColumn = lastColumn = column;
            return true;
        }

        private static bool ReadFlag(OfficeXmlNode entry, string name) =>
            entry.Attribute(name) is string value && System.Xml.XmlConvert.ToBoolean(value);

        private static uint BuildFlags(OfficeXmlNode ignoredError) {
            uint flags = 0;
            SetBit(ref flags, 0, ReadFlag(ignoredError, "evalError"));
            SetBit(ref flags, 1, ReadFlag(ignoredError, "emptyCellReference"));
            SetBit(ref flags, 2, ReadFlag(ignoredError, "numberStoredAsText"));
            SetBit(ref flags, 3, ReadFlag(ignoredError, "formulaRange"));
            SetBit(ref flags, 4, ReadFlag(ignoredError, "formula"));
            SetBit(ref flags, 5, ReadFlag(ignoredError, "twoDigitTextYear"));
            SetBit(ref flags, 6, ReadFlag(ignoredError, "unlockedFormula"));
            SetBit(ref flags, 7, ReadFlag(ignoredError, "listDataValidation"));
            return flags;
        }

        private static byte[] BuildHeaderPayload() {
            using var stream = new MemoryStream();
            WriteUInt16(stream, FeatHdrRecordType);
            WriteUInt16(stream, 0);
            WriteUInt32(stream, 0);
            WriteUInt32(stream, 0);
            WriteUInt16(stream, IsfIgnoredErrors);
            stream.WriteByte(1);
            WriteUInt32(stream, 0);
            return stream.ToArray();
        }

        private static byte[] BuildPayload(IgnoredErrorFeature feature) {
            using var stream = new MemoryStream();
            WriteUInt16(stream, FeatRecordType);
            WriteUInt16(stream, 0);
            WriteUInt32(stream, 0);
            WriteUInt32(stream, 0);
            WriteUInt16(stream, IsfIgnoredErrors);
            stream.WriteByte(0);
            WriteUInt32(stream, 0);
            WriteUInt16(stream, checked((ushort)feature.Ranges.Count));
            WriteUInt32(stream, 4);
            WriteUInt16(stream, 0);

            foreach (CellRange range in feature.Ranges) {
                WriteCellRange(stream, range);
            }

            WriteUInt32(stream, feature.Flags);
            return stream.ToArray();
        }

        private static void WriteCellRange(Stream stream, CellRange range) {
            WriteUInt16(stream, range.FirstRow);
            WriteUInt16(stream, range.LastRow);
            WriteUInt16(stream, range.FirstColumn);
            WriteUInt16(stream, range.LastColumn);
        }

        private static void SetBit(ref uint flags, int bit, bool value) {
            if (value) {
                flags |= 1U << bit;
            }
        }

        private static void WriteUInt16(Stream stream, int value) {
            stream.WriteByte((byte)(value & 0xff));
            stream.WriteByte((byte)((value >> 8) & 0xff));
        }

        private static void WriteUInt32(Stream stream, uint value) {
            stream.WriteByte((byte)(value & 0xff));
            stream.WriteByte((byte)((value >> 8) & 0xff));
            stream.WriteByte((byte)((value >> 16) & 0xff));
            stream.WriteByte((byte)((value >> 24) & 0xff));
        }

        private sealed class IgnoredErrorFeature {
            internal IgnoredErrorFeature(IReadOnlyList<CellRange> ranges, uint flags) {
                Ranges = ranges;
                Flags = flags;
            }

            internal IReadOnlyList<CellRange> Ranges { get; }

            internal uint Flags { get; }
        }

        private readonly struct CellRange {
            internal CellRange(ushort firstRow, ushort lastRow, ushort firstColumn, ushort lastColumn) {
                FirstRow = firstRow;
                LastRow = lastRow;
                FirstColumn = firstColumn;
                LastColumn = lastColumn;
            }

            internal ushort FirstRow { get; }

            internal ushort LastRow { get; }

            internal ushort FirstColumn { get; }

            internal ushort LastColumn { get; }
        }
    }
}
