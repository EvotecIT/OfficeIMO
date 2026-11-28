using OfficeIMO.OpenXml.Internal;
using static OfficeIMO.Word.OpenXml.WordXml;

namespace OfficeIMO.Word {
    internal static partial class WordDocumentTraversal {
        private const int MaxResolvedListTabStops = 1024;

        internal static WordTabStop CreateDetachedTabStop(WordParagraph paragraph, OfficeXmlNode tabStop) {
            var copy = new WordTabStop(paragraph) {
                Position = OfficeLength.Emus((long)(tabStop.WInt32("pos") ?? 0) * 635)
            };
            if (tabStop.WVal() is string alignment && WordOpenXmlValueTypeExtensions.TryParseOpenXmlValue(alignment, out WordTabAlignment parsedAlignment))
                copy.Alignment = parsedAlignment;
            if (tabStop.WAttr("leader") is string leader && WordOpenXmlValueTypeExtensions.TryParseOpenXmlValue(leader, out WordTabLeader parsedLeader))
                copy.Leader = parsedLeader;
            return copy;
        }

        private static OfficeXmlNode CloneListLevelTabStops(OfficeXmlNode level) {
            OfficeXmlNode tabs = level.WChild("pPr").WChild("tabs");
            if (tabs.IsNone) return default;
            OfficeXmlNode copy = tabs.CreateElement(W, "tabs");
            int count = 0;
            foreach (OfficeXmlNode tab in tabs.Children(W, "tab")) {
                if (count++ == MaxResolvedListTabStops) break;
                copy.Append(tab.Clone());
            }
            return copy;
        }
    }
}
