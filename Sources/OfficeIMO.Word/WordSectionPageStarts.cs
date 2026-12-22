using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.OpenXml.Internal;

namespace OfficeIMO.Word;

/// <summary>
/// Tells the page-break estimates of tables of contents, indexes and page fields which section breaks start a new
/// page.
/// </summary>
/// <remarks>
/// A paragraph's <c>w:sectPr</c> ends its section, and its <c>w:type</c> says how that section starts after the one
/// before it. The section after the break starts as the next <c>w:sectPr</c> says: the next paragraph's, or the
/// body's own for the last section. A missing type, or missing section properties, start on the next page.
/// </remarks>
internal sealed class WordSectionPageStarts {
    private const int W = OfficeXmlNamespaces.WordprocessingML;
    private readonly OfficeXmlNode _body;
    private HashSet<OfficeXmlNode>? _newPageBreaks;

    internal WordSectionPageStarts(OfficeXmlNode body) {
        _body = body;
    }

    /// <summary>Whether <paramref name="paragraph"/> ends a section and the section after it starts on a new page.</summary>
    internal bool StartsNewPageAfter(OfficeXmlNode paragraph) {
        OfficeXmlNode section = paragraph.Child(W, "pPr").Child(W, "sectPr");
        return section.Exists && (_newPageBreaks ??= FindNewPageBreaks(_body)).Contains(section);
    }

    private static HashSet<OfficeXmlNode> FindNewPageBreaks(OfficeXmlNode body) {
        var breaks = new List<OfficeXmlNode>();
        OfficeXmlNode final = default;
        foreach (OfficeXmlNode node in WordFieldInventory.EnumerateFieldContent(body)) {
            if (!node.Is(W, "sectPr")) continue;
            if (node.Parent == body) final = node;
            else if (node.Parent.Is(W, "pPr") && node.Parent.Parent.Is(W, "p")) breaks.Add(node);
        }

        var newPageBreaks = new HashSet<OfficeXmlNode>();
        for (int index = 0; index < breaks.Count; index++) {
            OfficeXmlNode next = index + 1 < breaks.Count ? breaks[index + 1] : final;
            if (StartsOnNewPage(next)) newPageBreaks.Add(breaks[index]);
        }
        return newPageBreaks;
    }

    private static bool StartsOnNewPage(OfficeXmlNode section) => section.IsNone ||
        section.Child(W, "type").Attribute(W, "val") is null or "nextPage" or "oddPage" or "evenPage";
}
