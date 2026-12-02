using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.OpenXml.Internal;

namespace OfficeIMO.Excel {
    /// <summary>Walks worksheet markup outside the cell grid, which can be large and is held apart from the rest.</summary>
    internal static class ExcelWorksheetMarkupScan {
        /// <summary>The elements below the worksheet root outside <c>sheetData</c>, in document order.</summary>
        internal static IEnumerable<OfficeXmlNode> MetadataDescendants(OfficeXmlNode worksheet) {
            for (OfficeXmlNode part = worksheet.FirstChild; part.Exists; part = part.NextSibling) {
                if (part.Is(OfficeXmlNamespaces.SpreadsheetML, "sheetData")) continue;
                for (OfficeXmlNode element = part; element.Exists; element = NextInDocumentOrder(element, part)) {
                    yield return element;
                }
            }
        }

        /// <summary>The elements with this name outside <c>sheetData</c>, in document order.</summary>
        internal static IEnumerable<OfficeXmlNode> MetadataDescendants(OfficeXmlNode worksheet, int namespaceId, string localName) {
            foreach (OfficeXmlNode element in MetadataDescendants(worksheet)) {
                if (element.Is(namespaceId, localName)) yield return element;
            }
        }

        /// <summary>Every element of <paramref name="root"/> including itself, in document order.</summary>
        internal static IEnumerable<OfficeXmlNode> SelfAndDescendants(OfficeXmlNode root) {
            for (OfficeXmlNode element = root; element.Exists; element = NextInDocumentOrder(element, root)) {
                yield return element;
            }
        }

        private static OfficeXmlNode NextInDocumentOrder(OfficeXmlNode element, OfficeXmlNode top) {
            if (element.FirstChild is { Exists: true } child) return child;
            for (OfficeXmlNode current = element; current.Exists && !current.Equals(top); current = current.Parent) {
                if (current.NextSibling is { Exists: true } sibling) return sibling;
            }
            return OfficeXmlNode.None;
        }
    }
}
