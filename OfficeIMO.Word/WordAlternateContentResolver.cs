using DocumentFormat.OpenXml;

namespace OfficeIMO.Word;

/// <summary>Selects the first markup-compatibility branch whose required namespaces OfficeIMO understands.</summary>
internal static class WordAlternateContentResolver {
    internal const string WordprocessingShapeNamespaceUri = "http://schemas.microsoft.com/office/word/2010/wordprocessingShape";
    internal const string SvgNamespaceUri = "http://schemas.microsoft.com/office/drawing/2016/SVG/main";
    private const string Chart2010NamespaceUri = "http://schemas.microsoft.com/office/drawing/2007/8/2/chart";
    private const string Chart2012NamespaceUri = "http://schemas.microsoft.com/office/drawing/2012/chart";
    private const string Chart2014NamespaceUri = "http://schemas.microsoft.com/office/drawing/2014/chart";

    private static readonly IReadOnlyDictionary<string, string> SupportedPrefixNamespaces =
        new Dictionary<string, string>(System.StringComparer.Ordinal) {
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

    internal static bool IsSupportedExtensionNamespace(string namespaceUri) => SupportedNamespaces.Contains(namespaceUri);

    /// <summary>Returns the first supported choice, or the fallback when no choice can be interpreted.</summary>
    internal static OpenXmlCompositeElement? SelectBranch(AlternateContent alternateContent) =>
        (OpenXmlCompositeElement?)SelectBranch(OfficeXmlNode.FromSdk(alternateContent)).SdkElement;

    private const int Mc = OfficeIMO.Core.Internal.OpenXml.OfficeXmlNamespaces.MarkupCompatibility;

    /// <summary>Returns the first supported <c>mc:Choice</c>, or the <c>mc:Fallback</c> when no choice can be interpreted.</summary>
    internal static OfficeXmlNode SelectBranch(OfficeXmlNode alternateContent) {
        foreach (OfficeXmlNode choice in alternateContent.Children(Mc, "Choice")) {
            if (AreRequiredNamespacesSupported(choice)) return choice;
        }
        return alternateContent.Child(Mc, "Fallback");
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
            OfficeXmlNode branch = SelectBranch(block);
            if (!branch.IsNone) {
                // Nested blocks are resolved in place first: their Requires prefixes may be declared on this branch.
                FlattenSelectedBranches(branch);
                OfficeXmlNode parent = block.Parent;
                foreach (OfficeXmlNode child in branch.Children().ToList()) {
                    child.Remove();
                    parent.InsertBefore(child, block);
                }
            }
            block.Remove();
        }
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

    /// <summary>Enumerates immediate content, flattening only selected compatibility wrappers.</summary>
    internal static IEnumerable<OpenXmlElement> EnumerateEffectiveChildren(OpenXmlElement parent) {
        foreach (OpenXmlElement child in parent.ChildElements) {
            if (child is AlternateContent alternateContent) {
                OpenXmlCompositeElement? branch = SelectBranch(alternateContent);
                if (branch != null) {
                    foreach (OpenXmlElement selectedChild in EnumerateEffectiveChildren(branch)) yield return selectedChild;
                }
            } else yield return child;
        }
    }

    private static bool AreRequiredNamespacesSupported(OfficeXmlNode choice) {
        string? requires = choice.Attribute("Requires");
        if (string.IsNullOrWhiteSpace(requires)) return false;
        string[] prefixes = requires!.Split(new[] { ' ', '\t', '\r', '\n' }, System.StringSplitOptions.RemoveEmptyEntries);
        return prefixes.Length > 0 && prefixes.All(prefix => {
            string? namespaceUri = OfficeIMO.Word.OpenXml.WordXmlNodes.LookupNamespace(choice, prefix);
            // Older OfficeIMO documents could omit the canonical declaration from header/footer parts.
            if (namespaceUri == null) SupportedPrefixNamespaces.TryGetValue(prefix, out namespaceUri);
            return namespaceUri != null && IsSupportedExtensionNamespace(namespaceUri);
        });
    }
}
