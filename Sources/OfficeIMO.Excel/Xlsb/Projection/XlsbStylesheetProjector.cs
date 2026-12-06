using OfficeIMO.Excel.Xlsb.Model;

namespace OfficeIMO.Excel.Xlsb.Projection {
    /// <summary>Projects BIFF12 formatting collections without changing their cell-format indices.</summary>
    internal static partial class XlsbStylesheetProjector {
        internal static void Install(ExcelDocument document, XlsbStylesheet source) {
            ArgumentNullException.ThrowIfNull(document);
            document.ReplaceWorkbookStyles(Create(source));
        }

        internal static ExcelStylesheet Create(XlsbStylesheet source) {
            ArgumentNullException.ThrowIfNull(source);
            ExcelStylesheet stylesheet = ExcelStylesheet.Parse(Array.Empty<byte>());
            XlsbStylesheetMarkup.Write(stylesheet.Root, source);
            return stylesheet;
        }
    }
}
