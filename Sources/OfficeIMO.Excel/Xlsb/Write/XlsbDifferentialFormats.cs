using OfficeIMO.Excel.OpenXml;
using OfficeIMO.Excel.Xlsb.Projection;

namespace OfficeIMO.Excel.Xlsb.Write {
    /// <summary>Checks references from worksheet content to the differential formats a native save writes.</summary>
    internal static class XlsbDifferentialFormats {
        /// <summary>The formats in the written stylesheet; the default one written when formatting was left out has none.</summary>
        internal static uint Count(ExcelDocument document) => XlsbWriteLoss.Omits(null, XlsbWriteLoss.Codes.Style)
            ? 0U : (uint)XlsbStylesheetPartWriter.DifferentialFormats(ExcelDocument.ReadWorkbookStyles(ExcelPartRef.Workbook(document))).Count();

        /// <summary>Refuses a filter or sort order that names a color through a format the stylesheet doesn't hold.</summary>
        internal static void Require(OfficeXmlNode owner, ExcelSheet sheet) {
            uint? count = null;
            void Visit(OfficeXmlNode node) {
                if (XlsbWorkbookMarkup.ReadUInt32(node, "dxfId") is uint format && format >= (count ??= Count(sheet.Document))) {
                    throw new NotSupportedException($"Native XLSB generation found a color filter or sort on worksheet '{sheet.Name}' whose differential format {format} is missing.");
                }
                foreach (OfficeXmlNode child in node.Children()) Visit(child);
            }
            if (owner.Exists) Visit(owner);
        }
    }
}
