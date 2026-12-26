using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Excel.Xlsb.Projection;
using OfficeIMO.Excel.Xlsb.Write;

namespace OfficeIMO.Excel.Xlsb.Biff12 {
    /// <summary>Maps a worksheet's CT_PhoneticPr to BrtPhoneticInfo (MS-XLSB 2.4.728) and back.</summary>
    internal static class XlsbPhoneticSettingsCodec {
        internal const string ElementName = "phoneticPr";
        internal const int BrtPhoneticInfo = 537;
        private static readonly string[] Types = { "halfwidthKatakana", "fullwidthKatakana", "Hiragana", "noConversion" };
        private static readonly string[] Alignments = { "noControl", "left", "center", "distributed" };
        private static readonly string[] Attributes = { "fontId", "type", "alignment" };

        internal static IReadOnlyList<XlsbGeneratedRecord> CreateRecords(OfficeXmlNode worksheet, string sheetName) {
            OfficeXmlNode settings = worksheet.Child(OfficeXmlNamespaces.SpreadsheetML, ElementName);
            if (settings.IsNone) return Array.Empty<XlsbGeneratedRecord>();
            uint font = XlsbWorkbookMarkup.ReadUInt32(settings, "fontId") ?? 0U;
            int type = Array.IndexOf(Types, settings.Attribute("type") ?? "fullwidthKatakana");
            int alignment = Array.IndexOf(Alignments, settings.Attribute("alignment") ?? "left");
            if (font > ushort.MaxValue || type < 0 || alignment < 0 || settings.FirstChild.Exists
                || XlsbWorkbookMarkup.UnsupportedAttribute(settings, Attributes) != null) {
                throw new NotSupportedException($"Native XLSB generation cannot encode the phonetic settings of worksheet '{sheetName}'.");
            }
            using var payload = new MemoryStream(10);
            XlsbPayloadWriter.WriteUInt16(payload, (ushort)font);
            XlsbPayloadWriter.WriteUInt32(payload, (uint)type);
            XlsbPayloadWriter.WriteUInt32(payload, (uint)alignment);
            return new[] { new XlsbGeneratedRecord(BrtPhoneticInfo, payload.ToArray()) };
        }

        internal static bool TryRead(XlsbRecord record, OfficeXmlNode settings) {
            if (record.Data.Length != 10) return false;
            var cursor = new XlsbBinaryCursor(record.Data);
            ushort font = cursor.ReadUInt16();
            uint type = cursor.ReadUInt32();
            uint alignment = cursor.ReadUInt32();
            if (type >= Types.Length || alignment >= Alignments.Length) return false;
            settings.SetUInt32Attribute("fontId", font);
            if (type != 1U) settings.SetAttribute("type", Types[type]);
            if (alignment != 1U) settings.SetAttribute("alignment", Alignments[alignment]);
            return true;
        }
    }
}
