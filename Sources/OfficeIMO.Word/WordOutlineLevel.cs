using OfficeIMO.Word.OpenXml;

namespace OfficeIMO.Word;

/// <summary>The outline level of a paragraph as Word resolves it, for the navigation pane, tables of contents and PDF bookmarks.</summary>
internal static class WordOutlineLevel {
    /// <summary>
    /// The level from 1 to 9, or 0 for body text. A built-in heading keeps its level whatever the paragraph sets. Otherwise the
    /// paragraph's own level counts first, then the nearest one of its style and the styles that is based on.
    /// </summary>
    /// <param name="properties">The <c>w:pPr</c> of the paragraph.</param>
    /// <param name="headingLevel">The level of the paragraph's style where its identifier is that of a built-in heading, or 0.</param>
    /// <param name="styleChain">The style of the paragraph, after the styles it is based on.</param>
    internal static int Get(OfficeXmlNode properties, int headingLevel, IReadOnlyList<OfficeXmlNode> styleChain) {
        if (headingLevel > 0) return headingLevel;
        int? level = WordXml.ParseInt32(properties.WChild("outlineLvl").WVal());
        for (int index = styleChain.Count - 1; index >= 0; index--) {
            // The identifiers of built-in styles are localized, their names are not.
            bool own = index == styleChain.Count - 1;
            if ((own || level == null) && GetHeadingLevel(styleChain[index]) is > 0 and int builtIn) return builtIn;
            level ??= WordXml.ParseInt32(styleChain[index].WChild("pPr").WChild("outlineLvl").WVal());
        }
        return level is >= 0 and <= 8 ? level.Value + 1 : 0;
    }

    /// <summary>The level that the name of a built-in heading style gives, or 0 for another style.</summary>
    internal static int GetHeadingLevel(OfficeXmlNode style) =>
        style.WChild("name").WVal() is { Length: 9 } name && name.StartsWith("heading ", StringComparison.OrdinalIgnoreCase) && name[8] is >= '1' and <= '9'
            ? name[8] - '0' : 0;
}
