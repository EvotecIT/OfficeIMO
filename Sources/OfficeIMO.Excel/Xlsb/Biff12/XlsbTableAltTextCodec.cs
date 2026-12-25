using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Excel.Xlsb.Projection;
using OfficeIMO.Excel.Xlsb.Write;

namespace OfficeIMO.Excel.Xlsb.Biff12 {
    /// <summary>Maps the alternative text a table keeps in its Office 2010 extension to BrtList14 (MS-XLSB 2.4.705) and back.</summary>
    internal static class XlsbTableAltTextCodec {
        internal const int BrtList14 = 1111;
        private const int BrtFRTBegin = 35;
        private const int BrtFRTEnd = 36;
        private const int Spreadsheet = OfficeXmlNamespaces.SpreadsheetML;
        private const string Excel2010 = "http://schemas.microsoft.com/office/spreadsheetml/2009/9/main";
        private const string ExtensionUri = "{504A1905-F514-4f6f-8877-14C23A59335A}";
        private const int MaximumTextLength = 25_000;
        internal const int MaximumSummaryLength = 50_000;
        // FRTProductVersion as Excel writes it around the other Office 2010 records.
        private static readonly byte[] Excel2010Version = { 0x02, 0x0E, 0x00, 0x00 };

        internal static IReadOnlyList<XlsbGeneratedRecord> CreateRecords(OfficeXmlNode table, string label, string sheetName) {
            var records = new List<XlsbGeneratedRecord>();
            foreach (OfficeXmlNode list in table.Children(Spreadsheet, "extLst")) {
                foreach (OfficeXmlNode extension in list.Children()) {
                    OfficeXmlNode text = extension.FirstChild;
                    string? altText = Decode(text, "altText"), summary = Decode(text, "altTextSummary");
                    if (records.Count != 0 || extension.Attribute("uri")?.Equals(ExtensionUri, StringComparison.OrdinalIgnoreCase) != true
                        || text.LocalName != "table" || text.NamespaceUri != Excel2010 || text.NextSibling.Exists || text.FirstChild.Exists
                        || altText?.Length > MaximumTextLength || summary?.Length > MaximumSummaryLength) {
                        throw new NotSupportedException($"Native XLSB generation cannot encode an extension of table '{label}' on worksheet '{sheetName}'.");
                    }
                    using var payload = new MemoryStream();
                    XlsbPayloadWriter.WriteUInt32(payload, 0U); // FRTBlank
                    XlsbPayloadWriter.WriteNullableWideString(payload, altText);
                    XlsbPayloadWriter.WriteNullableWideString(payload, summary);
                    records.Add(new XlsbGeneratedRecord(BrtFRTBegin, Excel2010Version));
                    records.Add(new XlsbGeneratedRecord(BrtList14, payload.ToArray()));
                    records.Add(new XlsbGeneratedRecord(BrtFRTEnd, Array.Empty<byte>()));
                }
            }
            return records;
        }

        private static string? Decode(OfficeXmlNode text, string name) =>
            text.Attribute(name) is string value ? Utilities.ExcelSanitizer.DecodeXString(value) : null;

        internal static void Append(OfficeXmlNode table, string? altText, string? summary) {
            OfficeXmlNode extension = XlsbWorksheetMarkup.Append(XlsbWorksheetMarkup.Append(table, "extLst"), "ext");
            extension.SetAttribute("uri", ExtensionUri);
            OfficeXmlNode text = extension.Append(extension.CreateElement(Excel2010, "table", "x14"));
            if (altText != null) text.SetAttribute("altText", Utilities.ExcelSanitizer.EncodeAttributeXString(altText));
            if (summary != null) text.SetAttribute("altTextSummary", Utilities.ExcelSanitizer.EncodeAttributeXString(summary));
        }
    }
}
