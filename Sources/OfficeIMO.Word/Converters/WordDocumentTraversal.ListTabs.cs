using OfficeIMO.OpenXml.Internal;

namespace OfficeIMO.Word {
    internal static partial class WordDocumentTraversal {
        private const int MaxResolvedListTabStops = 1024;

        private static OfficeXmlNode CloneListLevelTabStops(OfficeXmlNode tabs) {
            if (tabs.IsNone) return default;
            OfficeXmlNode snapshot = OfficeXmlNode.None.CreateElement(W, "tabs");
            int count = 0;
            foreach (OfficeXmlNode tab in tabs.Children(W, "tab")) {
                if (count++ == MaxResolvedListTabStops) break;
                snapshot.Append(tab);
            }
            return snapshot;
        }
    }
}
