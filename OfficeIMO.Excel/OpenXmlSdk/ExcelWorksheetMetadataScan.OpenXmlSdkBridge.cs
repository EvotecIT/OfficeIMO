using DocumentFormat.OpenXml;

namespace OfficeIMO.Excel {
    /// <summary>Text checks over SDK worksheet elements.</summary>
    internal static class ExcelWorksheetMetadataScan {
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
