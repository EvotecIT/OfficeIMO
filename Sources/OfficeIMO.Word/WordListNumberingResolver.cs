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
            if (memoizeResolutions) {
                NumberingByStyle = new Dictionary<string, StyleNumbering>(StringComparer.Ordinal);
                LinkedStyleByStyle = new Dictionary<string, ResolvedNumbering?>(StringComparer.Ordinal);
                LinkedLevelByStyle = new Dictionary<(int NumberId, string StyleId), int?>();
            }
            AddParagraphStyles(main?.FirstPart(WordPackageView.StylesRelationshipType));
            AddParagraphStyles(main?.FirstPart(WordPackageView.StylesWithEffectsRelationshipType));

            Dictionary<int, OfficeXmlNode> abstracts = GetCanonicalAbstractDefinitions(numbering);
            ListDefinitions = WordDocumentTraversal.BuildListNumberingDefinitions(numbering, abstracts);
            foreach (OfficeXmlNode instance in numbering.Children(W, "num")) {
                if (instance.WInt32("numId") is not int numberId ||
                    instance.Child(W, "abstractNumId").WInt32("val") is not int abstractId ||
                    !abstracts.TryGetValue(abstractId, out OfficeXmlNode abstractNum)) continue;

                if (abstractNum.ChildVal("multiLevelType") == "singleLevel") SingleLevelNumbers.Add(numberId);
                var overrides = new Dictionary<int, OfficeXmlNode>();
                foreach (OfficeXmlNode levelOverride in instance.Children(W, "lvlOverride")) {
                    OfficeXmlNode level = levelOverride.Child(W, "lvl");
                    if (!level.IsNone && levelOverride.WInt32("ilvl") is int index && !overrides.ContainsKey(index))
                        overrides.Add(index, level);
                }
                foreach (OfficeXmlNode abstractLevel in abstractNum.Children(W, "lvl")) {
                    if (abstractLevel.WInt32("ilvl") is not int index) continue;
                    AddLinkedStyle(numberId, index, overrides.TryGetValue(index, out OfficeXmlNode level) ? level : abstractLevel);
                }
                foreach (KeyValuePair<int, OfficeXmlNode> levelOverride in overrides)
                    AddLinkedStyle(numberId, levelOverride.Key, levelOverride.Value);
            }
        }

        private void AddLinkedStyle(int numberId, int index, OfficeXmlNode level) {
            if (level.Child(W, "pStyle").WVal() is not string linkedStyle) return;
            LinkedLevels[(numberId, linkedStyle)] = index;
            if (!LinkedStyles.ContainsKey(linkedStyle)) LinkedStyles.Add(linkedStyle, new ResolvedNumbering(numberId, index));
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
        internal Dictionary<(int NumberId, string StyleId), int> LinkedLevels { get; } = new();
        /// <summary>The numbers whose list has only its first level.</summary>
        internal HashSet<int> SingleLevelNumbers { get; } = new();
        internal Dictionary<string, ResolvedNumbering> LinkedStyles { get; } = new(StringComparer.Ordinal);
        internal IReadOnlyDictionary<int, WordDocumentTraversal.ListNumberingDefinition> ListDefinitions { get; }
        internal Dictionary<string, StyleNumbering>? NumberingByStyle { get; }
        internal Dictionary<string, ResolvedNumbering?>? LinkedStyleByStyle { get; }
        internal Dictionary<(int NumberId, string StyleId), int?>? LinkedLevelByStyle { get; }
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
    /// The list a paragraph of <paramref name="document"/> belongs to: its own numbering, its style's, or the level
    /// whose <c>w:pStyle</c> names its style. A <c>numId</c> of 0 removes numbering.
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
        bool hasDirectNumberId = numberId.HasValue;
        bool hasDirectLevel = level.HasValue;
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
            if (!numberId.HasValue && ResolveLinkedStyle(styleCatalog, styleId, cancellationToken) is { } linked) {
                numberId = linked.NumberId;
                level ??= linked.Level;
            }
            if (numberId > 0) {
                int? linkedLevel = ResolveLinkedLevel(styleCatalog, numberId.Value, styleId, cancellationToken);
                if (!hasDirectNumberId && !hasDirectLevel && linkedLevel.HasValue) {
                    level = linkedLevel.Value;
                } else if (!level.HasValue) {
                    level = linkedLevel ?? inherited.Level;
                }
            }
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

    private static StyleNumbering ResolveStyleNumbering(StyleCatalog catalog, string? styleId, CancellationToken cancellationToken) {
        if (string.IsNullOrWhiteSpace(styleId)) styleId = catalog.DefaultStyleId;
        if (string.IsNullOrWhiteSpace(styleId)) return default;
        if (catalog.NumberingByStyle?.TryGetValue(styleId!, out StyleNumbering cached) == true) return cached;

        int? numberId = null;
        int? level = null;
        string? currentStyleId = styleId;
        var visited = new HashSet<string>(StringComparer.Ordinal);
        while (!string.IsNullOrWhiteSpace(currentStyleId) && visited.Add(currentStyleId!)) {
            cancellationToken.ThrowIfCancellationRequested();
            if (visited.Count > MaximumStyleInheritanceDepth) throw new InvalidDataException("Word style inheritance exceeds the supported depth.");
            if (!catalog.ById.TryGetValue(currentStyleId!, out ParagraphStyleEntry? style)) {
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

    private static int? ResolveLinkedLevel(StyleCatalog catalog, int numberId, string? styleId, CancellationToken cancellationToken) {
        string? currentStyleId = string.IsNullOrWhiteSpace(styleId) ? catalog.DefaultStyleId : styleId;
        if (string.IsNullOrWhiteSpace(currentStyleId)) return null;
        (int NumberId, string StyleId) key = (numberId, currentStyleId!);
        if (catalog.LinkedLevelByStyle?.TryGetValue(key, out int? cached) == true) return cached;
        var visited = new HashSet<string>(StringComparer.Ordinal);
        while (!string.IsNullOrWhiteSpace(currentStyleId) && visited.Add(currentStyleId!)) {
            cancellationToken.ThrowIfCancellationRequested();
            if (visited.Count > MaximumStyleInheritanceDepth) throw new InvalidDataException("Word style inheritance exceeds the supported depth.");
            if (catalog.LinkedLevels.TryGetValue((numberId, currentStyleId!), out int level)) {
                if (catalog.LinkedLevelByStyle != null) catalog.LinkedLevelByStyle[key] = level;
                return level;
            }
            currentStyleId = catalog.ById.TryGetValue(currentStyleId!, out ParagraphStyleEntry? style)
                ? style.BasedOn
                : null;
        }
        if (catalog.LinkedLevelByStyle != null) catalog.LinkedLevelByStyle[key] = null;
        return null;
    }

    private static ResolvedNumbering? ResolveLinkedStyle(StyleCatalog catalog, string? styleId, CancellationToken cancellationToken) {
        string? currentStyleId = string.IsNullOrWhiteSpace(styleId) ? catalog.DefaultStyleId : styleId;
        if (string.IsNullOrWhiteSpace(currentStyleId)) return null;
        string cacheKey = currentStyleId!;
        if (catalog.LinkedStyleByStyle?.TryGetValue(cacheKey, out ResolvedNumbering? cached) == true) return cached;
        var visited = new HashSet<string>(StringComparer.Ordinal);
        while (!string.IsNullOrWhiteSpace(currentStyleId) && visited.Add(currentStyleId!)) {
            cancellationToken.ThrowIfCancellationRequested();
            if (visited.Count > MaximumStyleInheritanceDepth) throw new InvalidDataException("Word style inheritance exceeds the supported depth.");
            if (catalog.LinkedStyles.TryGetValue(currentStyleId!, out ResolvedNumbering numbering)) {
                if (catalog.LinkedStyleByStyle != null) catalog.LinkedStyleByStyle[cacheKey] = numbering;
                return numbering;
            }
            currentStyleId = catalog.ById.TryGetValue(currentStyleId!, out ParagraphStyleEntry? style)
                ? style.BasedOn
                : null;
        }
        if (catalog.LinkedStyleByStyle != null) catalog.LinkedStyleByStyle[cacheKey] = null;
        return null;
    }

}
