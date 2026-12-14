using OfficeIMO.Excel.OpenXml;
using OfficeIMO.OpenXml.Internal;

namespace OfficeIMO.Excel.LegacyXls.Write {
    internal static partial class LegacyXlsWriter {
        internal static bool SupportsWorksheetPhoneticProperties(OfficeXmlNode properties, out string? reason) {
            reason = null;
            if (properties.FirstChild.Exists) {
                reason = "worksheet phonetic settings";
                return false;
            }

            foreach (OfficeXmlAttribute attribute in properties.Attributes()) {
                if (!string.IsNullOrEmpty(attribute.NamespaceUri)
                    || (attribute.LocalName != "fontId"
                        && attribute.LocalName != "type"
                        && attribute.LocalName != "alignment")) {
                    reason = "worksheet phonetic settings";
                    return false;
                }
            }

            if (properties.HasAttributes && properties.UInt32Attribute("fontId") == null) {
                reason = "worksheet phonetic settings without fontId";
                return false;
            }

            if (properties.UInt32Attribute("fontId") > ushort.MaxValue) {
                reason = "worksheet phonetic font ids outside BIFF8 limits";
                return false;
            }

            if (!TryGetBiffPhoneticType(properties.Attribute("type"), out _)) {
                reason = "worksheet phonetic type";
                return false;
            }

            if (!TryGetBiffPhoneticAlignment(properties.Attribute("alignment"), out _)) {
                reason = "worksheet phonetic alignment";
                return false;
            }

            return true;
        }

        private static void WriteWorksheetPhoneticInfoRecords(Stream stream, ExcelSheet sheet) {
            if (TryCreateWorksheetPhoneticInfoPayload(sheet, out byte[]? payload)) {
                WriteRecord(stream, 0x00ed, payload!);
            }
        }

        private static bool TryCreateWorksheetPhoneticInfoPayload(ExcelSheet sheet, out byte[]? payload) {
            payload = null;
            if (Omits(sheet, LegacyXlsWritePreflight.Codes.Phonetic)) return false;
            OfficeXmlNode worksheet = ExcelPartRef.Worksheet(sheet).Root;
            OfficeXmlNode properties = default;
            foreach (OfficeXmlNode candidate in worksheet.Children(ViewNamespace, "phoneticPr")) {
                if (candidate.HasAttributes || candidate.FirstChild.Exists) {
                    properties = candidate;
                    break;
                }
            }
            if (properties.IsNone) {
                return false;
            }

            if (!SupportsWorksheetPhoneticProperties(properties, out string? reason)) {
                OmitOrRefuse(LegacyXlsWritePreflight.Codes.Phonetic, sheet, $"Native XLS saving does not yet support {reason ?? "worksheet phonetic settings"}. Save as .xlsx or remove this feature before saving as .xls.");
                return false;
            }

            if (properties.UInt32Attribute("fontId") is not uint font) {
                return false;
            }

            ushort fontId = checked((ushort)font);
            TryGetBiffPhoneticType(properties.Attribute("type"), out ushort typeCode);
            TryGetBiffPhoneticAlignment(properties.Attribute("alignment"), out ushort alignmentCode);

            using var stream = new MemoryStream();
            WriteUInt16(stream, fontId);
            WriteUInt16(stream, (ushort)(typeCode | (alignmentCode << 2)));
            WriteUInt16(stream, 0);
            payload = stream.ToArray();
            return true;
        }

        private static bool TryGetBiffPhoneticType(string? value, out ushort code) {
            code = value switch {
                "halfwidthKatakana" => 0,
                null or "fullwidthKatakana" => 1,
                "Hiragana" => 2,
                "noConversion" => 3,
                _ => ushort.MaxValue
            };
            return code != ushort.MaxValue;
        }

        private static bool TryGetBiffPhoneticAlignment(string? value, out ushort code) {
            code = value switch {
                "noControl" => 0,
                null or "left" => 1,
                "center" => 2,
                "distributed" => 3,
                _ => ushort.MaxValue
            };
            return code != ushort.MaxValue;
        }
    }
}
