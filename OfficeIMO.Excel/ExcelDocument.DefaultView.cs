using OfficeIMO.Core.Internal.OpenXml;

namespace OfficeIMO.Excel {
    public partial class ExcelDocument {
        internal static bool IsNeutralWorkbookViews(object views) =>
            IsNeutralWorkbookViews(OfficeXmlNode.FromSdk(views));

        internal static bool IsNeutralWorkbookViews(OfficeXmlNode views) {
            OfficeXmlNode view = views.FirstChild;
            return !views.HasAttributes && view.Is(OfficeXmlNamespaces.SpreadsheetML, "workbookView")
                && view.NextSibling.IsNone && !view.HasAttributes && view.FirstChild.IsNone;
        }
    }
}
