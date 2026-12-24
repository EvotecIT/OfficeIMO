using OfficeIMO.OpenXml.Internal;

namespace OfficeIMO.Word;

internal static partial class WordFieldUpdater {
    private static int CountParagraphPageBreaks(OfficeXmlNode paragraph, OfficeXmlNode stop = default) {
        const int W = FieldNamespace;
        OfficeXmlNode pageBreakBefore = paragraph.Child(W, "pPr").Child(W, "pageBreakBefore");
        int count = pageBreakBefore.Exists && pageBreakBefore.Attribute(W, "val") is null or "true" or "1" or "on" ? 1 : 0;
        foreach (OfficeXmlNode node in WordFieldInventory.EnumerateFieldContent(paragraph)) {
            if (node == stop) break;
            if (node.Is(W, "br") && node.Attribute(W, "type") == "page") count++;
        }
        return count;
    }
}
