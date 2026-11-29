using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Excel.Xlsb.Model;

namespace OfficeIMO.Excel.Xlsb.Projection {
    /// <summary>Projects and compares worksheet markup decoded from native feature records.</summary>
    internal static class XlsbWorksheetFeatureProjector {
        internal static void Apply(ExcelSheet sheet, XlsbSheet source) {
            ArgumentNullException.ThrowIfNull(sheet);
            ArgumentNullException.ThrowIfNull(source);
            if (source.FeatureElements.Count == 0) return;
            OfficeXmlNode worksheet = XlsbWorksheetMarkup.Root(sheet);
            OfficeXmlNode extensions = XlsbWorksheetMarkup.Child(worksheet, "extLst");
            foreach (OfficeXmlNode element in source.FeatureElements) worksheet.InsertBefore(element, extensions);
        }

        /// <summary>Compares direct worksheet children against the decoded source markup in record order.</summary>
        internal static bool Matches(OfficeXmlNode worksheet, XlsbSheet source, string name) {
            const int spreadsheet = OfficeXmlNamespaces.SpreadsheetML;
            var actual = worksheet.Children(spreadsheet, name).GetEnumerator();
            foreach (OfficeXmlNode expected in source.FeatureElements) {
                if (!expected.Is(spreadsheet, name)) continue;
                if (!actual.MoveNext() || !XlsbProjectionXmlComparer.SameContent(actual.Current, expected)) return false;
            }
            return !actual.MoveNext();
        }
    }
}
