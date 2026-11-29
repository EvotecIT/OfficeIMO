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

        private static int GetOrder(OfficeXmlNode element) {
            if (element.LocalName == "extLst") return int.MaxValue;
            if (element.NamespaceId != W) return 100;
            return element.LocalName switch {
                "cnfStyle" => 0,
                "tcW" => 1,
                "gridSpan" => 2,
                "hMerge" => 3,
                "vMerge" => 4,
                "tcBorders" => 5,
                "shd" => 6,
                "noWrap" => 7,
                "tcMar" => 8,
                "textDirection" => 9,
                "tcFitText" => 10,
                "vAlign" => 11,
                "hideMark" => 12,
                "cellIns" => 13,
                "cellDel" => 14,
                "cellMerge" => 15,
                "tcPrChange" => 16,
                _ => 100
            };
        }
    }
}
