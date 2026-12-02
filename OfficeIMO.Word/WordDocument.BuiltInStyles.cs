using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.OpenXml.Internal;
using OfficeIMO.Word.OpenXml;

namespace OfficeIMO.Word;

public partial class WordDocument {
    private BuiltInStyleIndex? _builtInStyleIndex;

    /// <summary>
    /// Finds this document's identifier for a built-in style: the style whose <c>w:name</c> is the built-in name,
    /// whatever its localized identifier, otherwise a style with the English identifier.
    /// </summary>
    /// <param name="builtInStyleId">The English built-in identifier, such as <c>Heading1</c> or <c>Quote</c>.</param>
    /// <returns>The document's identifier, or <see langword="null"/> when the document defines neither.</returns>
    internal string? FindBuiltInStyleId(string builtInStyleId) {
        if (_ownedModel is { } model) return model.Styles.FindBuiltInStyleId(builtInStyleId);
        if (GetUnparsedDefaultPackageStyles() is { } defaults) {
            return defaults.Dependencies.ContainsKey(builtInStyleId) ? builtInStyleId : null;
        }
        BuiltInStyleLookup lookup = GetBuiltInStyleLookup();
        if (lookup.TryGetStyleIdForBuiltInName(builtInStyleId, out string? styleId)) return styleId;
        // A definition under the English identifier counts only when it has the built-in style's type.
        return lookup.TryGetDefinition(builtInStyleId, out _, out string? type) &&
            WordBuiltInStyleNames.Classify(builtInStyleId, null, type) != null ? builtInStyleId : null;
    }

    /// <summary>
    /// Returns the identifier to apply for a built-in style: the document's own style for the built-in name, or the
    /// English identifier, which <see cref="EnsureStyleDefinition"/> creates when the document has no such style.
    /// </summary>
    internal string ResolveBuiltInStyleId(string builtInStyleId) => FindBuiltInStyleId(builtInStyleId) ?? builtInStyleId;

    /// <summary>Applies a built-in style, reusing the document's localized definition when it has one.</summary>
    /// <returns>The identifier the content now references.</returns>
    internal string UseBuiltInStyle(string builtInStyleId) {
        string? styleId = FindBuiltInStyleId(builtInStyleId);
        if (styleId != null && !string.Equals(styleId, builtInStyleId, StringComparison.Ordinal)) return styleId;
        EnsureStyleDefinition(builtInStyleId);
        return builtInStyleId;
    }

    /// <summary>
    /// Returns the identifier to store for a requested style identifier. An English built-in identifier the document
    /// does not define maps to the document's localized definition of that built-in style; any other identifier is kept
    /// and its library definition is added when the document lacks it.
    /// </summary>
    internal string UseStyleId(string styleId) {
        if (WordBuiltInStyleNames.IsBuiltInId(styleId) && GetUnparsedDefaultPackageStyles() == null &&
            !GetBuiltInStyleLookup().TryGetDefinition(styleId, out _, out _)) {
            return UseBuiltInStyle(styleId);
        }
        EnsureStyleDefinition(styleId);
        return styleId;
    }

    /// <summary>
    /// Classifies a style identifier this document uses: the English identifier of the built-in style it is, found
    /// through the definition's built-in name, or the identifier itself when it is an English built-in identifier
    /// without a definition naming another style.
    /// </summary>
    /// <returns>The English built-in identifier, or <see langword="null"/> for a custom style.</returns>
    internal string? GetBuiltInStyleId(string? styleId) {
        if (string.IsNullOrEmpty(styleId)) return null;
        if (_ownedModel is { } model) return model.Styles.GetBuiltInStyleId(styleId);
        if (GetUnparsedDefaultPackageStyles() != null) {
            return WordBuiltInStyleNames.IsBuiltInId(styleId) ? styleId : null;
        }
        if (GetBuiltInStyleLookup().TryGetDefinition(styleId!, out string? name, out string? type)) {
            return WordBuiltInStyleNames.Classify(styleId, name, type);
        }
        return WordBuiltInStyleNames.IsBuiltInId(styleId) ? styleId : null;
    }

    /// <summary>
    /// Returns the left indentation, in twips, a paragraph style gives through its <c>w:basedOn</c> chain and then the
    /// document's default paragraph properties, or 0. No identifier, or one the document does not define, means the
    /// default paragraph style, as Word reads it.
    /// </summary>
    internal int GetStyleIndentationBeforeTwips(string? styleId) {
        OfficeXmlNode defaults;
        IEnumerable<OfficeXmlNode> chain;
        if (_ownedModel != null) {
            OfficeXmlNode styles = GetStyleDefinitionsRoot();
            defaults = styles.WChild("docDefaults");
            chain = EnumerateOwnedParagraphStyleChain(styles, styleId);
        } else {
            WordStyleCatalog catalog = WordStyleCatalog.For(this);
            defaults = catalog.DocumentDefaultsNode();
            chain = catalog.StyleChainNodes(styleId, "paragraph");
            if (!string.IsNullOrEmpty(styleId) && !chain.Any()) chain = catalog.StyleChainNodes(null, "paragraph");
        }
        foreach (OfficeXmlNode style in chain) {
            if (TryReadLeftIndent(style.WChild("pPr").WChild("ind"), out int twips)) return twips;
        }
        return TryReadLeftIndent(defaults.WChild("pPrDefault").WChild("pPr").WChild("ind"), out int defaultTwips)
            ? defaultTwips
            : 0;

        static bool TryReadLeftIndent(OfficeXmlNode indentation, out int twips) {
            string? left = indentation.WAttr("left") ?? indentation.WAttr("start");
            return int.TryParse(left, System.Globalization.NumberStyles.Integer, System.Globalization.CultureInfo.InvariantCulture, out twips);
        }
    }

    private static IEnumerable<OfficeXmlNode> EnumerateOwnedParagraphStyleChain(OfficeXmlNode styles, string? styleId) {
        const int W = WordXml.W;
        OfficeXmlNode[] definitions = styles.ModelChildren("style").ToArray();
        OfficeXmlNode current = Find(styleId);
        if (current.IsNone) {
            current = definitions.FirstOrDefault(definition => definition.WAttr("type") == "paragraph" &&
                WordXml.ParseOnOff(definition.WAttr("default")) == true);
        }
        var visited = new HashSet<OfficeXmlNode>();
        while (current.Exists && visited.Add(current)) {
            yield return current;
            current = Find(current.Child(W, "basedOn").WVal());
        }

        OfficeXmlNode Find(string? id) {
            if (string.IsNullOrWhiteSpace(id)) return default;
            return definitions.FirstOrDefault(definition => definition.WAttr("styleId") == id &&
                (definition.WAttr("type") is null or "paragraph"));
        }
    }

    /// <summary>Returns the heading level, 1 to 9, of a style identifier, through its built-in name; otherwise 0.</summary>
    internal int GetHeadingLevel(string? styleId) => WordBuiltInStyleNames.GetHeadingLevel(GetBuiltInStyleId(styleId));

    /// <summary>
    /// Points generated content that references built-in styles by English identifier at the document's own
    /// definitions of those styles, so a localized template keeps one definition per built-in style.
    /// </summary>
    internal void LocalizeBuiltInStyleReferences(OfficeXmlNode root) {
        if (_ownedModel == null && GetUnparsedDefaultPackageStyles() != null) return;
        foreach (OfficeXmlNode reference in root.DescendantElements(excludeUnknownContent: true)) {
            // A reference to an identifier the document defines, such as an English Quote, is kept as written.
            if (reference.Is(WordXml.W, "pStyle") && reference.WVal() is { } styleId &&
                WordBuiltInStyleNames.IsBuiltInId(styleId) && !Styles.Contains(styleId) &&
                FindBuiltInStyleId(styleId) is { } localized && !string.Equals(localized, styleId, StringComparison.Ordinal)) {
                reference.SetAttribute(WordXml.W, "val", localized);
            }
        }
    }

    /// <summary>
    /// Returns the left indentation, in twips, a paragraph shows before numbering: its direct indent, otherwise the one its
    /// paragraph style gives. Indents added for quotes, lists and containers go on top of this, because a direct indent
    /// replaces the style's. Numbered paragraphs take their indent from the list, so they start from their direct indent.
    /// </summary>
    internal int GetEffectiveIndentationBeforeTwips(WordParagraph paragraph) {
        if (paragraph.IndentationBefore is { } direct) return checked((int)direct.ToTwips());
        if (paragraph.ParagraphNode.WChild("pPr").WChild("numPr").Exists) return 0;
        return GetStyleIndentationBeforeTwips(paragraph.StyleId);
    }

    /// <summary>Drops the built-in style index after a style is added, removed or renamed.</summary>
    internal void InvalidateBuiltInStyleIndex() => _builtInStyleIndex = null;

    private BuiltInStyleLookup GetBuiltInStyleLookup() {
        WordPartView? part = WordPackageView.For(this).Main?.FirstPart(WordPackageView.StylesRelationshipType);
        // While the styles part is unloaded, the shared style catalog answers from its identifier and name indexes,
        // so reading and inspecting a document never loads the styles DOM.
        if (part != null && part.RootIfLoaded.IsNone) {
            WordStyleCatalog catalog = WordStyleCatalog.For(this);
            if (catalog.IsStreamed) return new CatalogLookup(catalog);
        }
        // Once the raw package is handed out, edits to the styles DOM can't be observed, so the index is not reused.
        BuiltInStyleIndex? index = _builtInStyleIndex;
        OfficeXmlNode styles = part?.Root ?? default;
        // Over the loaded DOM the catalog scans every style per lookup, and paragraph styles are classified for every
        // paragraph, so a small index is kept. Adding, removing and renaming styles through OfficeIMO invalidates it,
        // and a replaced part rebuilds it.
        if (index != null && index.Styles == styles) return index;
        index = new BuiltInStyleIndex(styles);
        _builtInStyleIndex = index;
        return index;
    }

    /// <summary>The style facts built-in style resolution needs: definitions by identifier and by built-in name.</summary>
    private abstract class BuiltInStyleLookup {
        /// <summary>The name and <c>w:type</c> of the first definition with this identifier.</summary>
        internal abstract bool TryGetDefinition(string styleId, out string? name, out string? type);

        /// <summary>The identifier of the first definition named after this built-in style, with the built-in style's type.</summary>
        internal abstract bool TryGetStyleIdForBuiltInName(string builtInStyleId, out string? styleId);
    }

    private sealed class CatalogLookup : BuiltInStyleLookup {
        private readonly WordStyleCatalog _catalog;

        internal CatalogLookup(WordStyleCatalog catalog) => _catalog = catalog;

        internal override bool TryGetDefinition(string styleId, out string? name, out string? type) {
            WordStyleDefinitionsReader.StyleDefinition? definition = _catalog.FindDefinitionById(styleId);
            name = definition?.Name;
            type = definition?.Type;
            return definition != null;
        }

        internal override bool TryGetStyleIdForBuiltInName(string builtInStyleId, out string? styleId) {
            styleId = null;
            if (!WordBuiltInStyleNames.TryGetName(builtInStyleId, out string name)) return false;
            // The first referenceable style with the built-in name and the built-in style's type, as the loaded index picks it.
            styleId = _catalog.FindReferenceableByName(name, definition =>
                WordBuiltInStyleNames.Classify(definition.StyleId, definition.Name, definition.Type) == builtInStyleId)?.StyleId;
            return styleId != null;
        }
    }

    private sealed class BuiltInStyleIndex : BuiltInStyleLookup {
        private readonly Dictionary<string, (string? Name, string? Type)> _definitions = new(StringComparer.Ordinal);
        private readonly Dictionary<string, string> _idByBuiltInId = new(StringComparer.Ordinal);

        internal BuiltInStyleIndex(OfficeXmlNode styles) {
            Styles = styles;
            if (styles.IsNone) return;
            // The same filter as WordStyleCatalog.FindReferenceableByName: a style needs an identifier, and only the first
            // definition of an identifier is the one content resolves to.
            foreach (OfficeXmlNode style in styles.ModelChildren("style")) {
                string? id = style.WAttr("styleId");
                if (string.IsNullOrEmpty(id) || _definitions.ContainsKey(id!)) continue;
                string? name = style.WChild("name").WVal();
                string? type = style.WAttr("type");
                _definitions.Add(id!, (name, type));
                // Word itself keeps the first definition of a name; a style of another type never stands in.
                if (WordBuiltInStyleNames.GetId(name) is { } builtInId &&
                    WordBuiltInStyleNames.Classify(id, name, type) == builtInId && !_idByBuiltInId.ContainsKey(builtInId)) {
                    _idByBuiltInId.Add(builtInId, id!);
                }
            }
        }

        /// <summary>The loaded styles DOM the index was built from.</summary>
        internal OfficeXmlNode Styles { get; }

        internal override bool TryGetDefinition(string styleId, out string? name, out string? type) {
            bool found = _definitions.TryGetValue(styleId, out (string? Name, string? Type) definition);
            name = definition.Name;
            type = definition.Type;
            return found;
        }

        internal override bool TryGetStyleIdForBuiltInName(string builtInStyleId, out string? styleId) {
            bool found = _idByBuiltInId.TryGetValue(builtInStyleId, out string? id);
            styleId = id;
            return found;
        }
    }
}
