
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.OpenXml.Internal;
using OfficeIMO.Word.OpenXml;

namespace OfficeIMO.Word;

/// <summary>Selects the first markup-compatibility branch whose required namespaces OfficeIMO understands.</summary>
internal static class WordAlternateContentResolver {
    internal const string WordprocessingShapeNamespaceUri = "http://schemas.microsoft.com/office/word/2010/wordprocessingShape";
    internal const string SvgNamespaceUri = "http://schemas.microsoft.com/office/drawing/2016/SVG/main";
    private const string Chart2010NamespaceUri = "http://schemas.microsoft.com/office/drawing/2007/8/2/chart";
    private const string Chart2012NamespaceUri = "http://schemas.microsoft.com/office/drawing/2012/chart";
    private const string Chart2014NamespaceUri = "http://schemas.microsoft.com/office/drawing/2014/chart";

    private static readonly HashSet<string> SupportedNamespaces = new(System.StringComparer.Ordinal) {
        "http://schemas.microsoft.com/office/word/2010/wordprocessingCanvas",
        "http://schemas.microsoft.com/office/word/2010/wordprocessingDrawing",
        "http://schemas.microsoft.com/office/word/2010/wordprocessingGroup",
        "http://schemas.microsoft.com/office/word/2010/wordprocessingInk",
        WordprocessingShapeNamespaceUri,
        "http://schemas.microsoft.com/office/word/2010/wordml",
        "http://schemas.microsoft.com/office/word/2012/wordml",
        "http://schemas.microsoft.com/office/word/2015/wordml/symex",
        "http://schemas.microsoft.com/office/word/2016/wordml/cid",
        "http://schemas.microsoft.com/office/word/2018/wordml",
        "http://schemas.microsoft.com/office/word/2018/wordml/cex",
        "http://schemas.microsoft.com/office/word/2020/wordml/sdtdatahash",
        // Chart parts: Word draws the chart extensions of Office 2010, 2013 and 2016.
        Chart2010NamespaceUri,
        Chart2012NamespaceUri,
        Chart2014NamespaceUri,
        SvgNamespaceUri
    };

    // Older OfficeIMO versions wrote headers and footers whose choices require these prefixes without declaring them
    // where the choice can see them. A prefix bound in scope still resolves to its binding.
    private static readonly Dictionary<string, string> ConventionalPrefixNamespaces = new(System.StringComparer.Ordinal) {
        ["wpc"] = "http://schemas.microsoft.com/office/word/2010/wordprocessingCanvas",
        ["wp14"] = "http://schemas.microsoft.com/office/word/2010/wordprocessingDrawing",
        ["wpg"] = "http://schemas.microsoft.com/office/word/2010/wordprocessingGroup",
        ["wpi"] = "http://schemas.microsoft.com/office/word/2010/wordprocessingInk",
        ["wps"] = WordprocessingShapeNamespaceUri,
        ["w14"] = "http://schemas.microsoft.com/office/word/2010/wordml",
        ["w15"] = "http://schemas.microsoft.com/office/word/2012/wordml",
        ["w16se"] = "http://schemas.microsoft.com/office/word/2015/wordml/symex",
        ["w16cid"] = "http://schemas.microsoft.com/office/word/2016/wordml/cid",
        ["w16"] = "http://schemas.microsoft.com/office/word/2018/wordml",
        ["w16cex"] = "http://schemas.microsoft.com/office/word/2018/wordml/cex",
        ["w16sdtdh"] = "http://schemas.microsoft.com/office/word/2020/wordml/sdtdatahash",
        ["c14"] = Chart2010NamespaceUri,
        ["c15"] = Chart2012NamespaceUri,
        ["c16"] = Chart2014NamespaceUri,
        ["asvg"] = SvgNamespaceUri
    };

    private const int Mc = OfficeXmlNamespaces.MarkupCompatibility;

    private static string? ConventionalPrefixNamespace(string prefix) =>
        ConventionalPrefixNamespaces.TryGetValue(prefix, out string? namespaceUri) ? namespaceUri : null;

    internal static bool IsSupportedExtensionNamespace(string namespaceUri) => SupportedNamespaces.Contains(namespaceUri);

    /// <summary>Whether OfficeIMO reads a namespace a choice requires: ECMA-376 and the Office extensions above.</summary>
    internal static bool Understands(string? namespaceUri) =>
        namespaceUri != null && (OfficeMarkupCompatibility.IsEcma376(namespaceUri) || SupportedNamespaces.Contains(namespaceUri));

    // The Office 2016 chart namespaces Word writes in the Requires of a ChartEx drawing's choice.
    private static readonly HashSet<string> ChartExNamespaces = new(System.StringComparer.Ordinal) {
        "http://schemas.microsoft.com/office/drawing/2014/chartex",
        "http://schemas.microsoft.com/office/drawing/2015/9/8/chartex",
        "http://schemas.microsoft.com/office/drawing/2015/10/21/chartex",
        "http://schemas.microsoft.com/office/drawing/2016/5/9/chartex",
        "http://schemas.microsoft.com/office/drawing/2016/5/10/chartex",
        "http://schemas.microsoft.com/office/drawing/2016/5/11/chartex",
        "http://schemas.microsoft.com/office/drawing/2016/5/12/chartex",
        "http://schemas.microsoft.com/office/drawing/2016/5/13/chartex",
        "http://schemas.microsoft.com/office/drawing/2016/5/14/chartex"
    };

    /// <summary>
    /// Selects a branch as <see cref="SelectBranch"/> does, also reading choices that require the Office 2016 chart
    /// namespaces. Chart listings use it so ChartEx charts are found; rendering keeps the fallback, which for files Word
    /// saved holds a picture of the chart.
    /// </summary>
    internal static OfficeXmlNode SelectChartBranch(OfficeXmlNode alternateContent) =>
        alternateContent.Tree is { } tree
            ? new OfficeXmlNode(tree, OfficeMarkupCompatibility.SelectBranch(tree, alternateContent.Node,
                namespaceUri => Understands(namespaceUri) || namespaceUri != null && ChartExNamespaces.Contains(namespaceUri),
                ConventionalPrefixNamespace))
            : default;

    /// <summary>
    /// Returns the first supported <c>mc:Choice</c>, or the <c>mc:Fallback</c> when no choice can be interpreted. A choice with
    /// an Office 2016 chart counts as supported when the chart can be drawn.
    /// </summary>
    internal static OfficeXmlNode SelectBranch(OfficeXmlNode alternateContent) {
        if (alternateContent.Tree is not { } tree) return default;
        // Content inside the drawing of a chart is read while its branches are chosen, so it cannot ask for that drawing again.
        OfficeXmlNode outer = alternateContent.Ancestor(WordXml.W, "drawing");
        OfficeXmlNode chart = OfficeOpenXmlChartExReader.FindDrawnChoice(alternateContent,
            data => outer.Exists && data.Ancestor(WordXml.W, "drawing").Node == outer.Node ? default : WordChart.FindChartExPart(data.Ancestor(WordXml.W, "drawing"))?.Root ?? default,
            data => WordChart.CanProject(data.Ancestor(WordXml.W, "drawing")));
        return chart.Exists ? chart
            : new OfficeXmlNode(tree, OfficeMarkupCompatibility.SelectBranch(tree, alternateContent.Node, Understands, ConventionalPrefixNamespace));
    }

    /// <summary>
    /// Enumerates immediate content in document order, each <c>mc:AlternateContent</c> replaced by the children of the
    /// branch it selects.
    /// </summary>
    internal static IEnumerable<OfficeXmlNode> EnumerateEffectiveChildren(OfficeXmlNode parent) {
        for (OfficeXmlNode child = parent.IsNone ? default : parent.FirstChild; !child.IsNone; child = child.NextSibling) {
            if (!child.Is(Mc, "AlternateContent")) {
                yield return child;
                continue;
            }
            foreach (OfficeXmlNode selected in EnumerateEffectiveChildren(SelectBranch(child))) yield return selected;
        }
    }

    /// <summary>The first effective child with this name, looking through <c>mc:AlternateContent</c>; or none.</summary>
    internal static OfficeXmlNode EffectiveChild(OfficeXmlNode parent, int namespaceId, string localName) {
        foreach (OfficeXmlNode child in EnumerateEffectiveChildren(parent)) {
            if (child.Is(namespaceId, localName)) return child;
        }
        return default;
    }

    /// <summary>
    /// Replaces each <c>mc:AlternateContent</c> under <paramref name="root"/> with the content of the branch it selects,
    /// or removes it when no branch applies, so the subtree reads as plain markup. Blocks inside extension lists stay
    /// as written.
    /// </summary>
    internal static void FlattenSelectedBranches(OfficeXmlNode root) {
        for (OfficeXmlNode block = FindAlternateContent(root); !block.IsNone; block = FindAlternateContent(root)) {
            ReplaceWithSelectedBranch(block);
        }
    }

    /// <summary>
    /// Replaces the <c>mc:AlternateContent</c> blocks of <paramref name="story"/> that hold whole runs, paragraphs, rows or
    /// tables as <see cref="FlattenSelectedBranches"/> does. Those inside a run, which offer a drawing in two forms, stay,
    /// as do those in extension lists.
    /// </summary>
    internal static void FlattenSelectedText(OfficeXmlNode story) {
        List<OfficeXmlNode> blocks = story.Descendants(Mc, "AlternateContent").Where(IsSelectableText).ToList();
        foreach (OfficeXmlNode block in blocks) {
            if (block.IsAttached) ReplaceWithSelectedBranch(block, textOnly: true);
        }
    }

    /// <summary>Whether <see cref="FlattenSelectedText"/> has anything to replace in <paramref name="story"/>.</summary>
    internal static bool HasSelectableText(OfficeXmlNode story) => story.Descendants(Mc, "AlternateContent").Any(IsSelectableText);

    private static bool IsSelectableText(OfficeXmlNode block) {
        OfficeXmlNode parent = block.Parent;
        // A block directly in a version of another one stands where that one does.
        while (parent.NamespaceId == Mc) parent = parent.Parent;
        // Data in an extension list isn't read, so it stays as written.
        for (OfficeXmlNode outer = parent; outer.Exists; outer = outer.Parent) {
            if (string.Equals(outer.LocalName, "extLst", System.StringComparison.Ordinal)) return false;
        }
        return parent.NamespaceId == WordXml.W && parent.LocalName is "body" or "hdr" or "ftr" or "footnote" or "endnote" or "comment" or
            "txbxContent" or "tbl" or "tr" or "tc" or "p" or "hyperlink" or "ins" or "del" or "moveFrom" or "moveTo" or "sdtContent" or "customXml" or "smartTag" or "fldSimple";
    }

    private static void ReplaceWithSelectedBranch(OfficeXmlNode block, bool textOnly = false) {
        OfficeXmlNode branch = SelectBranch(block);
        if (!branch.IsNone) {
            // Nested blocks are resolved in place first: their Requires prefixes may be declared on this branch.
            if (textOnly) FlattenSelectedText(branch);
            else FlattenSelectedBranches(branch);
            OfficeXmlNode parent = block.Parent;
            foreach (OfficeXmlNode child in branch.Children().ToList()) {
                // A drawing left in two forms can require prefixes declared on this branch, which its copy declares itself.
                OfficeXmlNode placed = textOnly && HasAlternateContent(child) ? child.Clone(preserveMarkup: true) : child;
                child.Remove();
                parent.InsertBefore(placed, block);
            }
        }
        block.Remove();
    }

    /// <summary>Whether the subtree holds an <c>mc:AlternateContent</c> outside extension lists.</summary>
    internal static bool HasAlternateContent(OfficeXmlNode root) => !FindAlternateContent(root).IsNone;

    private static OfficeXmlNode FindAlternateContent(OfficeXmlNode element) {
        if (element.IsNone) return default;
        foreach (OfficeXmlNode child in element.Children()) {
            if (child.Is(Mc, "AlternateContent")) return child;
            if (string.Equals(child.LocalName, "extLst", System.StringComparison.Ordinal)) continue;
            OfficeXmlNode nested = FindAlternateContent(child);
            if (!nested.IsNone) return nested;
        }
        return default;
    }
}
