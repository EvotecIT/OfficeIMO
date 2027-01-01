using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.OpenXml.Internal;
using OfficeIMO.Word.OpenXml;
using System.Runtime.CompilerServices;
using static OfficeIMO.Word.OpenXml.WordXml;

namespace OfficeIMO.Word;

/// <summary>
/// Resolves the effective numbering attached to a paragraph, including numbering inherited
/// through paragraph styles and direct <c>w:numId="0"</c> cancellation.
/// </summary>
internal static class WordListNumberingResolver {
    private const int W = OfficeXmlNamespaces.WordprocessingML;
    private const int MaximumStyleInheritanceDepth = 256;
    private static readonly ConditionalWeakTable<WordDocument, CachedStyleCatalog> StyleCatalogs = new();

    /// <summary>
    /// Resolves abstract IDs to the first definition with the same authored numbering identity.
    /// Definitions without an identity remain independent; source XML is preserved.
    /// </summary>
    /// <summary>The level a numbering instance uses: its full level override, otherwise the abstract definition's level.</summary>
    internal static OfficeXmlNode GetEffectiveLevel(OfficeXmlNode instance, OfficeXmlNode abstractNumbering, int level) {
        foreach (OfficeXmlNode levelOverride in instance.Children(W, "lvlOverride")) {
            if (levelOverride.WInt32("ilvl") == level && levelOverride.Child(W, "lvl").Exists) return levelOverride.Child(W, "lvl");
        }
        foreach (OfficeXmlNode definition in abstractNumbering.Children(W, "lvl")) {
            if (definition.WInt32("ilvl") == level) return definition;
        }
        return default;
    }

    internal static Dictionary<int, OfficeXmlNode> GetCanonicalAbstractDefinitions(OfficeXmlNode numbering) {
        var definitions = new Dictionary<int, OfficeXmlNode>();
        var identities = new Dictionary<string, OfficeXmlNode>(StringComparer.OrdinalIgnoreCase);
        foreach (OfficeXmlNode definition in numbering.Children(W, "abstractNum")) {
            if (definition.WInt32("abstractNumId") is not int id || definitions.ContainsKey(id)) continue;
            OfficeXmlNode canonical = definition;
            string? identity = definition.ChildVal("nsid");
            if (!string.IsNullOrEmpty(identity)) {
                if (identities.TryGetValue(identity!, out OfficeXmlNode first)) canonical = first;
                else identities.Add(identity!, definition);
            }
            definitions.Add(id, canonical);
        }
        return definitions;
    }

    private sealed class CachedStyleCatalog {
        internal WordOwnedStyles? Styles;
        internal OfficeXmlNode Numbering;
        internal int NumberingRevision;
        internal StyleCatalog? Catalog;
    }

    internal sealed class StyleCatalog {
        internal StyleCatalog(WordDocument document, OfficeXmlNode numbering, bool memoizeResolutions = false)
            : this(WordPackageView.For(document).Main, numbering, memoizeResolutions) {
        }

        /// <summary>The paragraph styles and lists of a package's main part and the numbering root it uses.</summary>
        internal StyleCatalog(WordPartView? main, OfficeXmlNode numbering, bool memoizeResolutions = false) {
            AddParagraphStyles(main?.FirstPart(WordPackageView.StylesRelationshipType));
            AddParagraphStyles(main?.FirstPart(WordPackageView.StylesWithEffectsRelationshipType));

            Dictionary<int, OfficeXmlNode> abstracts = GetCanonicalAbstractDefinitions(numbering);
            ListDefinitions = WordDocumentTraversal.BuildListNumberingDefinitions(numbering, abstracts);
            var definitions = new Dictionary<int, OfficeXmlNode>();
            foreach (OfficeXmlNode instance in numbering.Children(W, "num")) {
                if (instance.WInt32("numId") is not int numberId ||
                    instance.Child(W, "abstractNumId").WInt32("val") is not int abstractId ||
                    !abstracts.TryGetValue(abstractId, out OfficeXmlNode abstractNum)) continue;

                if (abstractNum.ChildVal("multiLevelType") == "singleLevel") SingleLevelNumbers.Add(numberId);
                definitions[numberId] = abstractNum;
            }
            FindStylesWithoutLevel(definitions);
            if (memoizeResolutions) NumberingByStyle = new Dictionary<string, StyleNumbering>(StringComparer.Ordinal);
        }

        /// <summary>
        /// A level of a list numbers the paragraphs of one style and of those based on it that ask for the same number. The level goes to the style that its
        /// <c>w:pStyle</c> names, when that style has numbering of its own, and otherwise to the first one that asks for it.
        /// The name does not move a style to that level. A style that gets no level hands none down, so those based on it ask without it.
        /// </summary>
        private void FindStylesWithoutLevel(Dictionary<int, OfficeXmlNode> definitions) {
            var requests = new List<(string Style, OfficeXmlNode Definition)>();
            var requesting = new HashSet<string>(StringComparer.Ordinal);
            foreach (KeyValuePair<string, ParagraphStyleEntry> style in ById) {
                if (style.Value.Numbering is { NumberId: null, Level: null }) continue;
                StyleNumbering own = ResolveStyleNumbering(this, style.Key, default, strict: false);
                if (own.NumberId is not int number || !definitions.TryGetValue(number, out OfficeXmlNode definition)) continue;
                requests.Add((style.Key, definition));
                requesting.Add(style.Key);
            }

            var owners = new Dictionary<(OfficeXmlNode Definition, int Level), string>();
            foreach (OfficeXmlNode definition in requests.Select(request => request.Definition).Distinct()) {
                foreach (OfficeXmlNode level in definition.Children(W, "lvl")) {
                    if (level.WInt32("ilvl") is int index && level.Child(W, "pStyle").WVal() is string linked && requesting.Contains(linked))
                        owners[(definition, index)] = linked;
                }
            }
            foreach ((string style, OfficeXmlNode definition) in requests) {
                StyleNumbering own = ResolveStyleNumbering(this, style, default, strict: false);
                if (own.NumberId == null) continue;
                int level = own.Level ?? 0;
                if (!owners.TryGetValue((definition, level), out string? owner)) owners.Add((definition, level), style);
                // A linked style is numbered at the level it asks for.
                else if (owner != style && (!IsBasedOn(style, owner) || ResolveStyleNumbering(this, owner, default, strict: false).NumberId != own.NumberId))
                    StylesWithoutLevel.Add(style, new ResolvedNumbering(own.NumberId.Value, level));
            }
        }

        private bool IsBasedOn(string style, string ancestor) {
            string? current = style;
            for (int depth = 0; depth < MaximumStyleInheritanceDepth && ById.TryGetValue(current, out ParagraphStyleEntry? entry) &&
                !string.IsNullOrWhiteSpace(entry.BasedOn); depth++) {
                current = entry.BasedOn!;
                if (current == ancestor) return true;
            }
            return false;
        }

        private void AddParagraphStyles(WordPartView? part) {
            OfficeXmlNode root = part?.RootNamed(W, "styles") ?? default;
            foreach (OfficeXmlNode style in root.Children(W, "style")) {
                string? id = style.WAttr("styleId");
                if (style.WAttr("type") != "paragraph" || string.IsNullOrWhiteSpace(id) || ById.ContainsKey(id!)) continue;
                OfficeXmlNode numbering = style.Child(W, "pPr").Child(W, "numPr");
                ById.Add(id!, new ParagraphStyleEntry(style.Child(W, "basedOn").WVal(),
                    new StyleNumbering(numbering.Child(W, "numId").WInt32("val"), numbering.Child(W, "ilvl").WInt32("val"))));
                if (DefaultStyleId == null && WordXml.ParseOnOff(style.WAttr("default")) == true) DefaultStyleId = id;
            }
        }

        /// <summary>Paragraph styles by ID. The first definition across styles and styles with effects wins.</summary>
        internal Dictionary<string, ParagraphStyleEntry> ById { get; } = new(StringComparer.Ordinal);
        internal string? DefaultStyleId { get; private set; }
        /// <summary>The styles that ask for a level of a list that numbers another style, with that level. They keep its indents without a number.</summary>
        internal Dictionary<string, ResolvedNumbering> StylesWithoutLevel { get; } = new(StringComparer.Ordinal);
        /// <summary>The numbers whose list has only its first level.</summary>
        internal HashSet<int> SingleLevelNumbers { get; } = new();
        internal IReadOnlyDictionary<int, WordDocumentTraversal.ListNumberingDefinition> ListDefinitions { get; }
        internal Dictionary<string, StyleNumbering>? NumberingByStyle { get; }
    }

    internal readonly struct StyleNumbering {
        internal StyleNumbering(int? numberId, int? level) {
            NumberId = numberId;
            Level = level;
        }

        internal int? NumberId { get; }
        internal int? Level { get; }
    }

    internal sealed class ParagraphStyleEntry {
        internal ParagraphStyleEntry(string? basedOn, StyleNumbering numbering) {
            BasedOn = basedOn;
            Numbering = numbering;
        }

        internal string? BasedOn { get; }
        internal StyleNumbering Numbering { get; }
    }

    /// <summary>
    /// Builds a memoizing catalog. Inside a read-only pass over the same document the pass shares one catalog,
    /// so styles and numbering are read once for the whole pass.
    /// </summary>
    internal static StyleCatalog CreateStyleCatalog(WordDocument document) {
        if (ActiveReadOnlyPass.Value is { } pass && ReferenceEquals(pass.Document, document)) {
            return pass.Catalog ??= new StyleCatalog(document, document.GetNumberingNode(create: false), memoizeResolutions: true);
        }
        return new StyleCatalog(document, document.GetNumberingNode(create: false), memoizeResolutions: true);
    }

    /// <summary>
    /// Shares one style catalog across a read-only pass over <paramref name="document"/>, such as building an
    /// inspection snapshot, so each paragraph's list resolution does not revalidate the cached catalog.
    /// The pass must not change styles or numbering while the scope is active.
    /// </summary>
    internal static IDisposable BeginReadOnlyPass(WordDocument document) {
        var scope = new ReadOnlyPassScope(document, ActiveReadOnlyPass.Value);
        ActiveReadOnlyPass.Value = scope;
        return scope;
    }

    private static readonly AsyncLocal<ReadOnlyPassScope?> ActiveReadOnlyPass = new();

    private sealed class ReadOnlyPassScope : IDisposable {
        private readonly ReadOnlyPassScope? _previous;
        private bool _disposed;

        internal ReadOnlyPassScope(WordDocument document, ReadOnlyPassScope? previous) {
            Document = document;
            _previous = previous;
        }

        internal WordDocument Document { get; }
        internal StyleCatalog? Catalog { get; set; }

        public void Dispose() {
            if (_disposed) return;
            _disposed = true;
            ActiveReadOnlyPass.Value = _previous;
        }
    }

    internal static StyleCatalog GetCachedStyleCatalog(WordDocument document) {
        if (ActiveReadOnlyPass.Value is { } pass && ReferenceEquals(pass.Document, document)) {
            return pass.Catalog ??= new StyleCatalog(document, document.GetNumberingNode(create: false), memoizeResolutions: true);
        }
        return GetUnscopedStyleCatalog(document);
    }

    private static StyleCatalog GetUnscopedStyleCatalog(WordDocument document) {
        OfficeXmlNode numbering = document.GetNumberingNode(create: false);
        // Paragraphs can outlive their document. The detached numbering tree still has a revision.
        WordOwnedStyles? styles = document._ownedModel?.Styles;
        int revision = numbering.Tree?.Version ?? 0;
        CachedStyleCatalog cached = StyleCatalogs.GetValue(document, _ => new CachedStyleCatalog());
        lock (cached) {
            if (cached.Catalog == null || !ReferenceEquals(cached.Styles, styles) ||
                cached.Numbering != numbering || cached.NumberingRevision != revision) {
                cached.Catalog = new StyleCatalog(document, numbering);
                cached.Styles = styles;
                cached.Numbering = numbering;
                cached.NumberingRevision = revision;
            }
            return cached.Catalog;
        }
    }

    internal readonly struct ResolvedNumbering {
        internal ResolvedNumbering(int numberId, int level) {
            NumberId = numberId;
            Level = level;
        }

        internal int NumberId { get; }
        internal int Level { get; }
    }

    internal static bool TryResolve(WordParagraph paragraph, out ResolvedNumbering numbering, StyleCatalog? styleCatalog = null,
        CancellationToken cancellationToken = default) {
        numbering = default;
        if (paragraph == null || paragraph._document == null) return false;
        return TryResolve(paragraph.ParagraphNode, paragraph._document, out numbering, styleCatalog, cancellationToken);
    }

    /// <summary>
    /// The list a paragraph of <paramref name="document"/> belongs to: its own numbering or its style's. A level whose
    /// <c>w:pStyle</c> names a style without numbering doesn't number its paragraphs. A <c>numId</c> of 0 removes numbering.
    /// </summary>
    internal static bool TryResolve(OfficeXmlNode paragraph, WordDocument document, out ResolvedNumbering numbering, StyleCatalog? styleCatalog = null,
        CancellationToken cancellationToken = default) =>
        TryResolve(paragraph.Child(W, "pPr"), document, styleCatalog, out numbering, cancellationToken);

    /// <summary>The list a paragraph belonged to before a tracked change of its paragraph properties.</summary>
    internal static bool TryResolveBeforeRevision(OfficeXmlNode paragraph, WordDocument document, StyleCatalog styleCatalog,
        out ResolvedNumbering numbering, CancellationToken cancellationToken) {
        numbering = default;
        OfficeXmlNode change = paragraph.Child(W, "pPr").Child(W, "pPrChange");
        return change.Exists && TryResolve(change.Child(W, "pPr"), document, styleCatalog, out numbering, cancellationToken);
    }

    /// <summary>The list a paragraph belongs to under the styles and lists of <paramref name="styleCatalog"/>.</summary>
    internal static bool TryResolve(OfficeXmlNode paragraph, StyleCatalog styleCatalog, out ResolvedNumbering numbering) =>
        TryResolve(paragraph.Child(W, "pPr"), null, styleCatalog, out numbering, default);

    private static bool TryResolve(OfficeXmlNode properties, WordDocument? document, StyleCatalog? styleCatalog, out ResolvedNumbering numbering,
        CancellationToken cancellationToken) {
        cancellationToken.ThrowIfCancellationRequested();
        numbering = default;

        OfficeXmlNode direct = properties.Child(W, "numPr");
        int? numberId = direct.Child(W, "numId").WInt32("val");
        int? level = direct.Child(W, "ilvl").WInt32("val");
        if (numberId == 0) {
            return false;
        }

        // The common direct-numbering path needs no style catalog lookup.
        if (numberId > 0 && level.HasValue) {
            numbering = Resolved(numberId.Value, level.Value);
            return true;
        }

        if (!numberId.HasValue || !level.HasValue) {
            styleCatalog ??= GetCachedStyleCatalog(document!);
            string? styleId = properties.Child(W, "pStyle").WVal();
            StyleNumbering inherited = ResolveStyleNumbering(styleCatalog, styleId, cancellationToken);
            numberId ??= inherited.NumberId;
            level ??= inherited.Level;
        }

        if (!numberId.HasValue || numberId.Value <= 0) {
            return false;
        }

        numbering = Resolved(numberId.Value, level ?? 0);
        return true;

        // Word numbers every paragraph of a single-level list at its first level, whatever level the paragraph asks for.
        ResolvedNumbering Resolved(int number, int requested) => new(number, requested > 0 &&
            !(styleCatalog ??= GetCachedStyleCatalog(document!)).SingleLevelNumbers.Contains(number) ? requested : 0);
    }

    private static StyleNumbering ResolveStyleNumbering(StyleCatalog catalog, string? styleId, CancellationToken cancellationToken, bool strict = true) {
        if (string.IsNullOrWhiteSpace(styleId)) styleId = catalog.DefaultStyleId;
        if (string.IsNullOrWhiteSpace(styleId)) return default;
        if (catalog.NumberingByStyle?.TryGetValue(styleId!, out StyleNumbering cached) == true) return cached;

        int? numberId = null;
        int? level = null;
        string? currentStyleId = styleId;
        var visited = new HashSet<string>(StringComparer.Ordinal);
        while (!string.IsNullOrWhiteSpace(currentStyleId) && visited.Add(currentStyleId!)) {
            cancellationToken.ThrowIfCancellationRequested();
            if (visited.Count > MaximumStyleInheritanceDepth) {
                if (!strict) return default;
                throw new InvalidDataException("Word style inheritance exceeds the supported depth.");
            }
            if (catalog.StylesWithoutLevel.ContainsKey(currentStyleId!) || !catalog.ById.TryGetValue(currentStyleId!, out ParagraphStyleEntry? style)) {
                break;
            }

            numberId ??= style.Numbering.NumberId;
            level ??= style.Numbering.Level;
            if (numberId.HasValue && level.HasValue) {
                break;
            }

            currentStyleId = style.BasedOn;
        }

        var resolved = new StyleNumbering(numberId, level);
        if (catalog.NumberingByStyle != null) catalog.NumberingByStyle[styleId!] = resolved;
        return resolved;
    }
}
