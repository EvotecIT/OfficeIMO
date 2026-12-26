using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Excel.OpenXml;
using OfficeIMO.OpenXml.Internal;
using System.Text;

namespace OfficeIMO.Excel.LegacyXls.Write {
    internal static class LegacyXlsSortWriter {
        private const int Namespace = OfficeXmlNamespaces.SpreadsheetML;
        internal static bool SupportsWorksheetSortState(ExcelSheet sheet, out string? reason) {
            reason = null;
            OfficeXmlNode sortState = ExcelPartRef.Worksheet(sheet).Root.Child(Namespace, "sortState");
            if (sortState.IsNone) {
                return true;
            }

            if (!SupportsSortStateMetadata(sortState)) {
                reason = "sort states with unsupported metadata";
                return false;
            }

            int count = 0;
            foreach (OfficeXmlNode condition in sortState.Children(Namespace, "sortCondition")) {
                if (++count > 3) {
                    reason = "sort states with more than three sort keys";
                    return false;
                }

                if (!SupportsSortCondition(condition, out reason)) {
                    return false;
                }
            }

            return true;
        }

        internal static byte[]? CreateSortPayload(ExcelSheet sheet) {
            OfficeXmlNode sortState = ExcelPartRef.Worksheet(sheet).Root.Child(Namespace, "sortState");
            if (sortState.IsNone) {
                return null;
            }

            OfficeXmlNode first = sortState.Child(Namespace, "sortCondition");
            if (first.IsNone) {
                return null;
            }

            OfficeXmlNode second = first.NextSiblingNamed(Namespace, "sortCondition");
            OfficeXmlNode third = second.NextSiblingNamed(Namespace, "sortCondition");
            ushort flags = 0;
            if (sortState.BooleanAttribute("columnSort") == true) {
                flags |= 0x0001;
            }
            if (first.BooleanAttribute("descending") == true) {
                flags |= 0x0002;
            }
            if (second.BooleanAttribute("descending") == true) {
                flags |= 0x0004;
            }
            if (third.BooleanAttribute("descending") == true) {
                flags |= 0x0008;
            }
            if (sortState.BooleanAttribute("caseSensitive") == true) {
                flags |= 0x0010;
            }
            if (sortState.Attribute("sortMethod") == "pinYin") {
                flags |= 0x0400;
            }

            string key1 = first.Attribute("ref") ?? string.Empty;
            string key2 = second.Attribute("ref") ?? string.Empty;
            string key3 = third.Attribute("ref") ?? string.Empty;

            using var stream = new MemoryStream();
            WriteUInt16(stream, flags);
            stream.WriteByte(checked((byte)key1.Length));
            stream.WriteByte(checked((byte)key2.Length));
            stream.WriteByte(checked((byte)key3.Length));
            WriteUnicodeStringNoCch(stream, key1);
            WriteUnicodeStringNoCch(stream, key2);
            WriteUnicodeStringNoCch(stream, key3);
            stream.WriteByte(0);
            return stream.ToArray();
        }

        private static bool SupportsSortCondition(OfficeXmlNode condition, out string? reason) {
            reason = null;
            if (!SupportsSortConditionMetadata(condition)) {
                reason = "sort states with unsupported metadata";
                return false;
            }

            if (condition.Attribute("sortBy") is { } sortBy && sortBy != "value") {
                reason = "sort states with color or icon sort conditions";
                return false;
            }

            if (!string.IsNullOrWhiteSpace(condition.Attribute("customList"))) {
                reason = "sort states with custom-list sort conditions";
                return false;
            }

            if (condition.Attribute("dxfId") != null || condition.Attribute("iconSet") != null || condition.Attribute("iconId") != null) {
                reason = "sort states with color or icon sort conditions";
                return false;
            }

            string? reference = condition.Attribute("ref");
            if (string.IsNullOrWhiteSpace(reference)) {
                reason = "sort states with missing sort-key references";
                return false;
            }

            if (reference!.Length > byte.MaxValue) {
                reason = "sort states with sort-key references longer than 255 characters";
                return false;
            }

            return true;
        }

        private static bool SupportsSortStateMetadata(OfficeXmlNode sortState) {
            if (ExcelBinaryMarkup.HasUnsupportedFormattingCollectionContent(sortState)) return false;

            foreach (OfficeXmlNode child in sortState.Children()) {
                if (!child.Is(Namespace, "sortCondition")) {
                    return false;
                }
            }

            foreach (OfficeXmlAttribute attribute in sortState.Attributes()) {
                if (LegacyXlsWritePreflight.IsRevisionIdentifier(attribute)) continue;
                if (!string.IsNullOrEmpty(attribute.NamespaceUri)) {
                    return false;
                }

                switch (attribute.LocalName) {
                    case "ref":
                    case "columnSort":
                    case "caseSensitive":
                    case "sortMethod":
                        break;
                    default:
                        return false;
                }
            }

            return true;
        }

        private static bool SupportsSortConditionMetadata(OfficeXmlNode condition) {
            if (condition.FirstChild.Exists || ExcelBinaryMarkup.HasUnsupportedFormattingCollectionContent(condition)) {
                return false;
            }

            foreach (OfficeXmlAttribute attribute in condition.Attributes()) {
                if (LegacyXlsWritePreflight.IsRevisionIdentifier(attribute)) continue;
                if (!string.IsNullOrEmpty(attribute.NamespaceUri)) {
                    return false;
                }

                switch (attribute.LocalName) {
                    case "descending":
                    case "sortBy":
                    case "ref":
                    case "customList":
                    case "dxfId":
                    case "iconSet":
                    case "iconId":
                        break;
                    default:
                        return false;
                }
            }

            return true;
        }

        private static void WriteUnicodeStringNoCch(Stream stream, string value) {
            byte[] encoded = EncodeUnicodeString(value, out byte flags);
            stream.WriteByte(flags);
            stream.Write(encoded, 0, encoded.Length);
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
            stream.WriteByte((byte)(value >> 8));
        }
    }
}
