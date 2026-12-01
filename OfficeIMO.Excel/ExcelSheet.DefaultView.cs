using OfficeIMO.OpenXml.Internal;

namespace OfficeIMO.Excel {
    public partial class ExcelSheet {
        // Excel imports row heights differently when a worksheet has no sheetView.
        // Keep a neutral workbook view in newly generated worksheets and after unfreezing.
        /// <summary>The default workbook view for writers that emit worksheet XML.</summary>
        internal const string DefaultSheetViewsXml = "<x:sheetViews xmlns:x=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\"><x:sheetView workbookViewId=\"0\" /></x:sheetViews>";

        internal static bool IsNeutralSheetViews(object views) => IsNeutralSheetViews(OfficeXmlNode.FromSdk(views));

        internal static bool IsNeutralSheetViews(OfficeXmlNode views) {
            OfficeXmlNode view = views.FirstChild;
            if (views.HasAttributes || !view.Is(WorksheetMarkup, "sheetView") || view.NextSibling.Exists
                || view.Attributes().Count != 1 || view.UInt32Attribute("workbookViewId") != 0U) return false;

            OfficeXmlNode selection = view.FirstChild;
            return selection.IsNone || selection.NextSibling.IsNone && IsNeutralSheetSelection(selection);
        }

        internal static bool IsNeutralSheetSelection(OfficeXmlNode selection) =>
            selection.Is(WorksheetMarkup, "selection") && selection.Attributes().Count == 2 && selection.FirstChild.IsNone
            && selection.InnerText.Length == 0 && !ExcelDocument.HasMiscellaneousPartChildren(selection)
            && selection.Attribute("activeCell") == "A1" && selection.Attribute("sqref") == "A1";

        internal static void EnsureDefaultSheetView(OfficeXmlNode worksheet) {
            OfficeXmlNode views = worksheet.Child(WorksheetMarkup, "sheetViews");
            if (views.IsNone) views = InsertWorksheetElement(worksheet, "sheetViews");
            if (views.Child(WorksheetMarkup, "sheetView").IsNone)
                views.Append(views.CreateElement(WorksheetMarkup, "sheetView")).SetUInt32Attribute("workbookViewId", 0U);
        }
    }
}
