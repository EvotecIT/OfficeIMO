using OfficeIMO.OpenXml.Internal;
using static OfficeIMO.Word.OpenXml.WordXml;

namespace OfficeIMO.Word {
    internal static class WordTableCellPropertiesNormalizer {
        internal static void Normalize(OfficeXmlNode properties) {
            if (properties.Children().Count < 2) return;

            OfficeXmlNode[] ordered = properties.Elements().OrderBy(GetOrder).ToArray();
            OfficeXmlNode current = properties.FirstChild;
            foreach (OfficeXmlNode item in ordered) {
                if (item == current) {
                    current = current.NextSibling;
                    continue;
                }

                foreach (OfficeXmlNode element in ordered) element.Remove();
                foreach (OfficeXmlNode element in ordered) properties.Append(element);
                return;
            }
        }

        // Schema children first, in schema order; other w: and foreign elements after them; extLst last.
        private static int GetOrder(OfficeXmlNode element) {
            if (element.LocalName == "extLst") return int.MaxValue;
            int rank = TableCellPropertiesOrder.RankOf(element.NamespaceId, element.LocalName);
            return rank >= 0 ? rank : 100;
        }
    }
}
