using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Excel.OpenXml;
using OfficeIMO.OpenXml.Internal;
using System.Xml;

namespace OfficeIMO.Excel.LegacyXls.Write {
    internal static class LegacyXlsDataConsolidationWriter {
        private const int Spreadsheet = OfficeXmlNamespaces.SpreadsheetML;
        private const string ExternalLinkPathRelationshipType = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/externalLinkPath";

        internal static bool SupportsWorksheetDataConsolidation(ExcelSheet sheet, out string? reason) {
            reason = null;
            return TryCreatePayload(sheet, out _, out reason);
        }

        internal static bool TryCreatePayload(ExcelSheet sheet, out byte[]? payload) {
            return TryCreatePayload(sheet, out payload, out _);
        }

        internal static IReadOnlyList<byte[]> CreateReferencePayloads(ExcelSheet sheet) {
            OfficeXmlNode dataConsolidate = sheet.WorksheetMetadataRoot.Child(Spreadsheet, "dataConsolidate");
            if (dataConsolidate.IsNone) {
                return Array.Empty<byte[]>();
            }

            var payloads = new List<byte[]>();
            foreach (OfficeXmlNode dataReference in GetDataReferences(dataConsolidate)) {
                if (TryCreateReferencePayload(sheet, dataReference, out byte[]? payload, out _)) {
                    payloads.Add(payload!);
                }
            }

            return payloads;
        }

        internal static IReadOnlyList<byte[]> CreateNamePayloads(ExcelSheet sheet) {
            OfficeXmlNode dataConsolidate = sheet.WorksheetMetadataRoot.Child(Spreadsheet, "dataConsolidate");
            if (dataConsolidate.IsNone) {
                return Array.Empty<byte[]>();
            }

            var payloads = new List<byte[]>();
            foreach (OfficeXmlNode dataReference in GetDataReferences(dataConsolidate)) {
                if (TryCreateNamePayload(sheet, dataReference, out byte[]? payload, out _)) {
                    payloads.Add(payload!);
                }
            }

            return payloads;
        }

        private static bool TryCreatePayload(ExcelSheet sheet, out byte[]? payload, out string? reason) {
            payload = null;
            reason = null;
            OfficeXmlNode dataConsolidate = sheet.WorksheetMetadataRoot.Child(Spreadsheet, "dataConsolidate");
            if (dataConsolidate.IsNone) {
                return true;
            }

            if (!SupportsDataReferences(sheet, dataConsolidate, out reason)) {
                return false;
            }

            if (dataConsolidate.Children().ToList().Any(child => !child.Is(Spreadsheet, "dataRefs"))) {
                reason = "data consolidation source references";
                return false;
            }

            if (!SupportsKnownAttributes(dataConsolidate)) {
                reason = "data consolidation metadata";
                return false;
            }

            if (!TryGetFunction(dataConsolidate.Attribute("function") ?? "sum", out ushort function)) {
                reason = "data consolidation functions";
                return false;
            }

            bool usesLeftLabels = ReadBoolean(dataConsolidate, "leftLabels") || ReadBoolean(dataConsolidate, "startLabels");
            bool usesTopLabels = ReadBoolean(dataConsolidate, "topLabels");
            bool linksToSourceData = ReadBoolean(dataConsolidate, "link");

            payload = new byte[8];
            WriteUInt16(payload, 0, function);
            WriteUInt16(payload, 2, usesLeftLabels ? (ushort)1 : (ushort)0);
            WriteUInt16(payload, 4, usesTopLabels ? (ushort)1 : (ushort)0);
            WriteUInt16(payload, 6, linksToSourceData ? (ushort)1 : (ushort)0);
            return true;
        }

        private static bool SupportsDataReferences(ExcelSheet sheet, OfficeXmlNode dataConsolidate, out string? reason) {
            reason = null;
            foreach (OfficeXmlNode references in dataConsolidate.Children(Spreadsheet, "dataRefs")) {
                if (!SupportsDataReferencesCollection(references)) {
                    reason = "data consolidation source references";
                    return false;
                }

                foreach (OfficeXmlNode dataReference in references.Children(Spreadsheet, "dataRef")) {
                    bool hasName = !string.IsNullOrWhiteSpace(dataReference.Attribute("name"));
                    if (hasName) {
                        if (!TryCreateNamePayload(sheet, dataReference, out _, out reason)) {
                            return false;
                        }
                    } else if (!TryCreateReferencePayload(sheet, dataReference, out _, out reason)) {
                        return false;
                    }
                }
            }

            return true;
        }

        private static bool SupportsDataReferencesCollection(OfficeXmlNode references) {
            if (ExcelDocument.HasMiscellaneousPartChildren(references)
                || references.Children().ToList().Any(child => !child.Is(Spreadsheet, "dataRef"))) {
                return false;
            }

            foreach (OfficeXmlAttribute attribute in references.Attributes()) {
                if (!string.IsNullOrEmpty(attribute.NamespaceUri)) {
                    return false;
                }

                if (!string.Equals(attribute.LocalName, "count", StringComparison.Ordinal)) {
                    return false;
                }
            }

            return true;
        }

        private static bool TryCreateReferencePayload(ExcelSheet sheet, OfficeXmlNode dataReference, out byte[]? payload, out string? reason) {
            payload = null;
            reason = null;
            if (dataReference.FirstChild.Exists || !SupportsKnownReferenceAttributes(dataReference)) {
                reason = "data consolidation source references";
                return false;
            }

            if (!string.IsNullOrWhiteSpace(dataReference.Attribute("name"))) {
                reason = "data consolidation named source references";
                return false;
            }

            string? relationshipId = GetRelationshipId(dataReference);
            bool hasExternalSource = !string.IsNullOrWhiteSpace(relationshipId);

            string? sheetName = dataReference.Attribute("sheet");
            string? reference = dataReference.Attribute("ref");
            if (!hasExternalSource && string.IsNullOrWhiteSpace(sheetName)) {
                reason = "data consolidation source references";
                return false;
            }

            if (hasExternalSource && !string.IsNullOrWhiteSpace(sheetName)) {
                reason = "external data consolidation sheet-qualified source references";
                return false;
            }

            if (string.IsNullOrWhiteSpace(reference)) {
                reason = "data consolidation source references";
                return false;
            }

            if (!TryParseRange(reference!, out ushort firstRow, out byte firstColumn, out ushort lastRow, out byte lastColumn)) {
                reason = "data consolidation source references outside BIFF8 worksheet limits";
                return false;
            }

            string source;
            if (hasExternalSource) {
                if (!TryGetExternalSource(ExcelPartRef.WorksheetForMetadata(sheet), relationshipId!, out string? externalSource, out reason)) {
                    return false;
                }

                source = ((char)0x01) + externalSource!;
            } else {
                source = ((char)0x02) + sheetName!;
            }

            if (source.Length > ushort.MaxValue) {
                reason = "data consolidation source references outside BIFF8 limits";
                return false;
            }

            if (GetReferencePayloadLength(source) > ushort.MaxValue) {
                reason = "data consolidation source reference payload lengths outside BIFF8 limits";
                return false;
            }

            using var stream = new MemoryStream();
            WriteUInt16(stream, firstRow);
            WriteUInt16(stream, lastRow);
            stream.WriteByte(firstColumn);
            stream.WriteByte(lastColumn);
            WriteUInt16(stream, checked((ushort)source.Length));
            WriteUnicodeStringNoCch(stream, source);
            payload = stream.ToArray();
            return true;
        }

        private static long GetReferencePayloadLength(string source) {
            return 8L + GetUnicodeStringNoCchPayloadLength(source);
        }

        private static long GetUnicodeStringNoCchPayloadLength(string text) {
            bool compressed = text.All(ch => ch <= byte.MaxValue);
            return 1L + (compressed ? text.Length : 2L * text.Length);
        }

        private static bool TryCreateNamePayload(ExcelSheet sheet, OfficeXmlNode dataReference, out byte[]? payload, out string? reason) {
            payload = null;
            reason = null;
            if (dataReference.FirstChild.Exists || !SupportsKnownReferenceAttributes(dataReference)) {
                reason = "data consolidation source references";
                return false;
            }

            string? relationshipId = GetRelationshipId(dataReference);
            bool hasExternalSource = !string.IsNullOrWhiteSpace(relationshipId);

            string? name = dataReference.Attribute("name");
            if (string.IsNullOrWhiteSpace(name)) {
                reason = "data consolidation source references";
                return false;
            }

            if (name!.Length > byte.MaxValue) {
                reason = "data consolidation named references longer than 255 characters";
                return false;
            }

            if (!string.IsNullOrWhiteSpace(dataReference.Attribute("ref"))) {
                reason = "named data consolidation source references with explicit cell ranges";
                return false;
            }

            string? sheetName = dataReference.Attribute("sheet");
            if (hasExternalSource && !string.IsNullOrWhiteSpace(sheetName)) {
                reason = "external data consolidation sheet-scoped named source references";
                return false;
            }

            string source;
            if (hasExternalSource) {
                if (!TryGetExternalSource(ExcelPartRef.WorksheetForMetadata(sheet), relationshipId!, out string? externalSource, out reason)) {
                    return false;
                }

                source = ((char)0x01) + externalSource!;
            } else {
                source = string.IsNullOrWhiteSpace(sheetName)
                    ? string.Empty
                    : ((char)0x02) + sheetName!;
            }

            if (source.Length > ushort.MaxValue) {
                reason = "data consolidation named references outside BIFF8 limits";
                return false;
            }

            if (GetNamePayloadLength(name, source) > ushort.MaxValue) {
                reason = "data consolidation named reference payload lengths outside BIFF8 limits";
                return false;
            }

            using var stream = new MemoryStream();
            WriteShortUnicodeString(stream, name);
            WriteUInt16(stream, checked((ushort)source.Length));
            if (source.Length > 0) {
                WriteUnicodeStringNoCch(stream, source);
            }

            payload = stream.ToArray();
            return true;
        }

        private static long GetNamePayloadLength(string name, string source) {
            long sourcePayloadLength = source.Length == 0 ? 0 : GetUnicodeStringNoCchPayloadLength(source);
            return 1L + GetUnicodeStringNoCchPayloadLength(name) + 2L + sourcePayloadLength;
        }

        private static bool TryParseRange(string reference, out ushort firstRow, out byte firstColumn, out ushort lastRow, out byte lastColumn) {
            firstRow = lastRow = 0;
            firstColumn = lastColumn = 0;
            string normalizedReference = reference.Trim().Replace("$", string.Empty);
            int row1;
            int column1;
            int row2;
            int column2;
            if (ExcelA1.TryParseRange(normalizedReference, out row1, out column1, out row2, out column2)) {
                return TryConvertRange(row1, column1, row2, column2, out firstRow, out firstColumn, out lastRow, out lastColumn);
            }

            if (ExcelA1.TryParseCellReferenceFast(normalizedReference, out row1, out column1)) {
                return TryConvertRange(row1, column1, row1, column1, out firstRow, out firstColumn, out lastRow, out lastColumn);
            }

            return false;
        }

        private static bool TryConvertRange(int row1, int column1, int row2, int column2, out ushort firstRow, out byte firstColumn, out ushort lastRow, out byte lastColumn) {
            firstRow = lastRow = 0;
            firstColumn = lastColumn = 0;
            if (row1 < 1 || row2 < row1 || row2 > 65536 || column1 < 1 || column2 < column1 || column2 > 256) {
                return false;
            }

            firstRow = checked((ushort)(row1 - 1));
            lastRow = checked((ushort)(row2 - 1));
            firstColumn = checked((byte)(column1 - 1));
            lastColumn = checked((byte)(column2 - 1));
            return true;
        }

        private static string? GetRelationshipId(OfficeXmlNode element) {
            string? id = element.Attributes()
                .FirstOrDefault(attribute => string.Equals(attribute.LocalName, "id", StringComparison.Ordinal)
                    && !string.IsNullOrEmpty(attribute.NamespaceUri))
                .Value;
            return string.IsNullOrWhiteSpace(id)
                ? element.Attributes()
                    .FirstOrDefault(attribute => string.Equals(attribute.LocalName, "id", StringComparison.Ordinal)
                        && string.IsNullOrEmpty(attribute.NamespaceUri))
                    .Value
                : id;
        }

        private static bool TryGetExternalSource(ExcelPartRef worksheetPart, string relationshipId, out string? source, out string? reason) {
            source = null;
            reason = null;
            var relationship = worksheetPart.GetExternalRelationship(relationshipId);
            if (relationship == null) {
                reason = "external data consolidation source relationships";
                return false;
            }

            if (!string.Equals(relationship.Value.Type, ExternalLinkPathRelationshipType, StringComparison.Ordinal)) {
                reason = "external data consolidation source relationship types";
                return false;
            }

            string target = relationship.Value.Target.OriginalString;
            if (string.IsNullOrWhiteSpace(target)) {
                reason = "external data consolidation source relationships";
                return false;
            }

            source = target;
            return true;
        }

        private static bool SupportsKnownAttributes(OfficeXmlNode element) {
            if (ExcelDocument.HasMiscellaneousPartChildren(element)) return false;
            foreach (OfficeXmlAttribute attribute in element.Attributes()) {
                if (!string.IsNullOrEmpty(attribute.NamespaceUri)) {
                    return false;
                }

                switch (attribute.LocalName) {
                    case "function":
                    case "leftLabels":
                    case "startLabels":
                    case "topLabels":
                    case "link":
                        break;
                    default:
                        return false;
                }
            }

            return true;
        }

        private static bool SupportsKnownReferenceAttributes(OfficeXmlNode element) {
            if (ExcelDocument.HasMiscellaneousPartChildren(element)) return false;
            foreach (OfficeXmlAttribute attribute in element.Attributes()) {
                if (attribute.LocalName == "id") {
                    continue;
                }

                if (!string.IsNullOrEmpty(attribute.NamespaceUri)) {
                    return false;
                }

                switch (attribute.LocalName) {
                    case "ref":
                    case "name":
                    case "sheet":
                    case "id":
                        break;
                    default:
                        return false;
                }
            }

            return true;
        }

        private static bool TryGetFunction(string function, out ushort value) {
            value = function switch {
                "average" => 0,
                "countNums" => 1,
                "count" => 2,
                "max" => 3,
                "min" => 4,
                "product" => 5,
                "stdDev" => 6,
                "stdDevp" => 7,
                "sum" => 8,
                "var" => 9,
                "varp" => 10,
                _ => ushort.MaxValue
            };
            return value != ushort.MaxValue;
        }

        private static bool ReadBoolean(OfficeXmlNode node, string name) =>
            node.Attribute(name) is string value && XmlConvert.ToBoolean(value);

        private static IEnumerable<OfficeXmlNode> GetDataReferences(OfficeXmlNode consolidation) {
            foreach (OfficeXmlNode references in consolidation.Children(Spreadsheet, "dataRefs")) {
                foreach (OfficeXmlNode reference in references.Children(Spreadsheet, "dataRef")) yield return reference;
            }
        }

        private static void WriteUInt16(byte[] buffer, int offset, ushort value) {
            buffer[offset] = (byte)(value & 0xff);
            buffer[offset + 1] = (byte)((value >> 8) & 0xff);
        }

        private static void WriteUInt16(Stream stream, ushort value) {
            stream.WriteByte((byte)(value & 0xff));
            stream.WriteByte((byte)((value >> 8) & 0xff));
        }

        private static void WriteShortUnicodeString(Stream stream, string text) {
            stream.WriteByte(checked((byte)text.Length));
            WriteUnicodeStringNoCch(stream, text);
        }

        private static void WriteUnicodeStringNoCch(Stream stream, string text) {
            bool compressed = text.All(ch => ch <= byte.MaxValue);
            stream.WriteByte(compressed ? (byte)0x00 : (byte)0x01);
            foreach (char ch in text) {
                if (compressed) {
                    stream.WriteByte((byte)(ch & 0xff));
                } else {
                    WriteUInt16(stream, ch);
                }
            }
        }
    }
}
