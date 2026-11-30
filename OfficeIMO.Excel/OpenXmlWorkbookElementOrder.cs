using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.OpenXml.Internal;

namespace OfficeIMO.Excel {
    internal static class OpenXmlWorkbookElementOrder {
        internal static void InsertInOrder(object workbook, object element) {
            ArgumentNullException.ThrowIfNull(workbook);
            ArgumentNullException.ThrowIfNull(element);
            InsertInOrder(OfficeXmlNode.FromSdk(workbook), OfficeXmlNode.FromSdk(element));
        }

        internal static void InsertInOrder(OfficeXmlNode workbook, OfficeXmlNode element) {
            int order = OrderOf(element.LocalName);
            for (OfficeXmlNode child = workbook.FirstChild; child.Exists; child = child.NextSibling) {
                if (child.NamespaceId == OfficeXmlNamespaces.SpreadsheetML && OrderOf(child.LocalName) > order) {
                    workbook.InsertBefore(element, child);
                    return;
                }
            }
            workbook.Append(element);
        }

        private static int OrderOf(string name) => name switch {
            "fileVersion" => 1,
            "fileSharing" => 2,
            "workbookPr" => 3,
            "workbookProtection" => 4,
            "bookViews" => 5,
            "sheets" => 6,
            "functionGroups" => 7,
            "externalReferences" => 8,
            "definedNames" => 9,
            "calcPr" => 10,
            "oleSize" => 11,
            "customWorkbookViews" => 12,
            "pivotCaches" => 13,
            "smartTagPr" => 14,
            "smartTagTypes" => 15,
            "webPublishing" => 16,
            "fileRecoveryPr" => 17,
            "webPublishObjects" => 18,
            "extLst" => 20,
            _ => 19
        };
    }
}
