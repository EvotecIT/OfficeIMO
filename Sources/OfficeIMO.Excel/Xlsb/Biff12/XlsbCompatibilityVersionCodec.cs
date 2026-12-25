using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Excel.Xlsb.Model;
using OfficeIMO.Excel.Xlsb.Projection;
using OfficeIMO.Excel.Xlsb.Write;

namespace OfficeIMO.Excel.Xlsb.Biff12 {
    /// <summary>
    /// Maps the workbook's compatibility version to BrtWorkbookCompatibilityVersion (MS-XLSB 2.4.872) and back. Version 2 makes
    /// LEN, MID, FIND, SEARCH and REPLACE count an emoji as one character, so formula results depend on it.
    /// </summary>
    internal static class XlsbCompatibilityVersionCodec {
        internal const int BrtWorkbookCompatibilityVersion = 5135;
        private const int BrtFRTBegin = 35;
        private const int BrtFRTEnd = 36;
        private const int Spreadsheet = OfficeXmlNamespaces.SpreadsheetML;
        private const string VersionNamespace = "http://schemas.microsoft.com/office/spreadsheetml/2024/workbookCompatibilityVersion";
        private const string ExtensionUri = "{D14903EA-33C4-47F7-8F05-3474C54BE107}";
        // FRTProductVersion as Excel writes it around other future records.
        private static readonly byte[] ProductVersion = { 0x02, 0x0E, 0x00, 0x00 };

        internal static (uint WarnBelow, uint Set)? Find(OfficeXmlNode workbook) {
            foreach (OfficeXmlNode extension in workbook.Child(Spreadsheet, "extLst").Children(Spreadsheet, "ext")) {
                foreach (OfficeXmlNode version in extension.Children()) {
                    if (version.LocalName != "version" || version.NamespaceUri != VersionNamespace
                        || XlsbWorkbookMarkup.ReadUInt32(version, "setVersion") is not uint set) continue;
                    // The record can't ask for a newer version than the one it sets.
                    return (Math.Min(set, XlsbWorkbookMarkup.ReadUInt32(version, "warnBelowVersion") ?? 0U), set);
                }
            }
            return null;
        }

        internal static void Write(Stream output, (uint WarnBelow, uint Set)? version) {
            if (version is not { } value) return;
            using var payload = new MemoryStream(12);
            XlsbPayloadWriter.WriteUInt32(payload, 0U); // FRTBlank
            XlsbPayloadWriter.WriteUInt32(payload, value.WarnBelow);
            XlsbPayloadWriter.WriteUInt32(payload, value.Set);
            XlsbRecordWriter.Write(output, BrtFRTBegin, ProductVersion);
            XlsbRecordWriter.Write(output, BrtWorkbookCompatibilityVersion, payload.ToArray());
            XlsbRecordWriter.Write(output, BrtFRTEnd);
        }

        internal static (uint WarnBelow, uint Set)? Read(XlsbRecord record) {
            if (record.Data.Length != 12) return null;
            var cursor = new XlsbBinaryCursor(record.Data);
            cursor.Skip(4);
            return (cursor.ReadUInt32(), cursor.ReadUInt32());
        }

        internal static void Apply(OfficeXmlNode workbook, XlsbWorkbook source) {
            if (source.CompatibilityVersion is not { } value) return;
            OfficeXmlNode extensions = XlsbWorkbookMarkup.Child(workbook, "extLst");
            if (extensions.IsNone) extensions = XlsbWorkbookMarkup.Add(workbook, "extLst");
            OfficeXmlNode extension = XlsbWorksheetMarkup.Append(extensions, "ext");
            extension.SetAttribute("uri", ExtensionUri);
            OfficeXmlNode version = extension.Append(extension.CreateElement(VersionNamespace, "version", "xlwcv"));
            version.SetUInt32Attribute("warnBelowVersion", value.WarnBelow);
            version.SetUInt32Attribute("setVersion", value.Set);
        }
    }
}
