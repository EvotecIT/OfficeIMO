using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Spreadsheet;

namespace OfficeIMO.Excel {
    internal static class ExcelWorksheetMetadataScan {
        internal static IEnumerable<T> MetadataDescendants<T>(this Worksheet worksheet) where T : OpenXmlElement {
            for (OpenXmlElement? part = worksheet.FirstChild; part != null; part = part.NextSibling()) {
                if (part is SheetData) continue;
                for (OpenXmlElement? element = part; element != null; element = NextInDocumentOrder(element, part)) {
                    if (element is T typed) yield return typed;
                }
            }
        }

        internal static bool HasCarriageReturnText(OpenXmlElement root) {
            for (OpenXmlElement? element = root; element != null; element = NextInDocumentOrder(element, root)) {
                if (element is OpenXmlLeafTextElement text && text.Text?.IndexOf('\r') >= 0) return true;
            }
            return false;
        }

        private static OpenXmlElement? NextInDocumentOrder(OpenXmlElement element, OpenXmlElement top) {
            if (element.FirstChild is { } child) return child;
            for (OpenXmlElement? current = element; current != null && !ReferenceEquals(current, top); current = current.Parent) {
                if (current.NextSibling() is { } sibling) return sibling;
            }
            return null;
        }
    }
}
