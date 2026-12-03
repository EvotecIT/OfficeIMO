using System.Runtime.CompilerServices;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.OpenXml.Internal;
using OfficeIMO.Word.OpenXml;
using StyleDefinition = OfficeIMO.Word.WordStyleDefinitionsReader.StyleDefinition;

namespace OfficeIMO.Word;

/// <summary>
/// The style definitions of one styles part as read-only callers see them: the styles in document order, lookup by
/// identifier, default styles, <c>w:basedOn</c> chains and the document defaults. A catalog is reused until the styles
/// tree changes.
/// </summary>
internal sealed class WordStyleCatalog {
    private static readonly WordStyleCatalog Empty = new(default);
    private static readonly ConditionalWeakTable<OfficeXmlTree, OwnedState> OwnedCatalogs = new();

    private readonly OfficeXmlNode _root;
    private readonly List<StyleDefinition> _definitions = new();
    private readonly Dictionary<string, StyleDefinition> _firstById = new(StringComparer.Ordinal);
    private readonly Dictionary<string, StyleDefinition>? _firstByName;

    /// <summary>The catalog last read from one styles tree, with the tree version it was read at.</summary>
    private sealed class OwnedState {
        internal int Version;
        internal int Root;
        internal WordStyleCatalog? Catalog;
    }

    private WordStyleCatalog(OfficeXmlNode root) {
        _root = root;
        if (root.IsNone) return;
        foreach (OfficeXmlNode style in root.ModelChildren("style")) _definitions.Add(new StyleDefinition(style));
        foreach (StyleDefinition definition in _definitions) {
            if (definition.StyleId != null && !_firstById.ContainsKey(definition.StyleId)) _firstById.Add(definition.StyleId, definition);
            string? name = definition.Name?.Trim();
            if (name != null) {
                _firstByName ??= new Dictionary<string, StyleDefinition>(StringComparer.OrdinalIgnoreCase);
                if (!_firstByName.ContainsKey(name)) _firstByName.Add(name, definition);
            }
        }
    }

    /// <summary>Returns the catalog of <paramref name="document"/>'s styles part, reusing the one already read.</summary>
    internal static WordStyleCatalog For(WordDocument document) {
        WordPackageModel? model = document._ownedModel ?? (document.IsDisposed ? document.DisposedReadModel : null);
        return model == null ? Empty : For(model.StylesRoot(create: false));
    }

    /// <summary>The catalog of a styles root, reused until the tree changes.</summary>
    internal static WordStyleCatalog For(OfficeXmlNode root) {
        if (root.Tree is not { } tree) return Empty;
        OwnedState state = OwnedCatalogs.GetValue(tree, _ => new OwnedState());
        lock (state) {
            if (state.Catalog != null && state.Version == tree.Version && state.Root == root.Node) return state.Catalog;
            var created = new WordStyleCatalog(root);
            state.Catalog = created;
            state.Version = tree.Version;
            state.Root = root.Node;
            return created;
        }
    }

    /// <summary>Every top-level style in document order.</summary>
    internal IReadOnlyList<StyleDefinition> Definitions => _definitions;

    /// <summary>The number of top-level styles.</summary>
    internal int Count => _definitions.Count;

    /// <summary>Whether any style has <paramref name="styleId"/>, whatever its type.</summary>
    internal bool Contains(string styleId) => _firstById.ContainsKey(styleId);

    /// <summary>The document defaults (<c>w:docDefaults</c>) as a node, or <see cref="OfficeXmlNode.None"/>.</summary>
    internal OfficeXmlNode DocumentDefaultsNode => _root.IsNone ? default : _root.WChild("docDefaults");

    /// <summary>The identifier of the first style of the <c>w:type</c> token <paramref name="type"/> marked as the default.</summary>
    internal string? DefaultStyleId(string type) {
        foreach (StyleDefinition definition in _definitions) {
            if (definition.IsDefault && string.Equals(definition.Type, type, StringComparison.Ordinal)) return definition.StyleId;
        }
        return null;
    }

    /// <summary>The first style with <paramref name="styleId"/>, whatever its type, as a node.</summary>
    internal OfficeXmlNode FindNodeById(string? styleId) =>
        styleId != null && _firstById.TryGetValue(styleId, out StyleDefinition? definition) ? definition.Node : default;

    /// <summary>The first style whose trimmed <c>w:name</c> matches <paramref name="name"/>, ignoring case, as a node.</summary>
    internal OfficeXmlNode FindNodeByName(string name) => FindDefinitionByName(name)?.Node ?? default;

    /// <summary>The facts of the first style with <paramref name="styleId"/>, whatever its type.</summary>
    internal StyleDefinition? FindDefinitionById(string? styleId) =>
        !string.IsNullOrEmpty(styleId) && _firstById.TryGetValue(styleId!, out StyleDefinition? definition) ? definition : null;

    /// <summary>
    /// The facts of the first style whose <c>w:name</c> matches <paramref name="name"/>, both trimmed and ignoring case.
    /// Built-in style identifiers are localized in some documents while their names stay English.
    /// </summary>
    internal StyleDefinition? FindDefinitionByName(string name) =>
        _firstByName != null && _firstByName.TryGetValue(name.Trim(), out StyleDefinition? definition) ? definition : null;

    /// <summary>
    /// The first style named <paramref name="name"/> that content can reference and <paramref name="accept"/> takes:
    /// it has an identifier, and that identifier resolves back to this definition rather than to an earlier style that
    /// holds the same identifier, so malformed files with shared names, shared identifiers or missing identifiers resolve
    /// the same way every time.
    /// </summary>
    internal StyleDefinition? FindReferenceableByName(string name, Func<StyleDefinition, bool> accept) {
        foreach (StyleDefinition definition in FindDefinitionsByName(name)) {
            if (string.IsNullOrEmpty(definition.StyleId) || !accept(definition)) continue;
            if (_firstById.TryGetValue(definition.StyleId!, out StyleDefinition? first) && ReferenceEquals(first, definition)) return definition;
        }
        return null;
    }

    /// <summary>
    /// The facts of every style whose <c>w:name</c> matches <paramref name="name"/>, in document order, so a caller
    /// that needs one type can take the first of that type even when a style of another type shares the name.
    /// </summary>
    internal IEnumerable<StyleDefinition> FindDefinitionsByName(string name) {
        string trimmed = name.Trim();
        if (_firstByName == null || !_firstByName.TryGetValue(trimmed, out StyleDefinition? first)) yield break;
        yield return first;
        // Later styles with the same name are rare, so only a caller that skips the first one pays for the scan.
        bool afterFirst = false;
        foreach (StyleDefinition definition in _definitions) {
            if (ReferenceEquals(definition, first)) { afterFirst = true; continue; }
            if (afterFirst && string.Equals(definition.Name?.Trim(), trimmed, StringComparison.OrdinalIgnoreCase)) yield return definition;
        }
    }

    /// <summary>The facts of the first style with <paramref name="styleId"/> that has no type or the type <paramref name="type"/>.</summary>
    internal StyleDefinition? FindDefinition(string? styleId, string type) {
        if (string.IsNullOrEmpty(styleId) || !_firstById.TryGetValue(styleId!, out StyleDefinition? first)) return null;
        if (first.Matches(type)) return first;
        // A later definition with the same identifier can still match the requested type.
        foreach (StyleDefinition definition in _definitions) {
            if (string.Equals(definition.StyleId, styleId, StringComparison.Ordinal) && definition.Matches(type)) return definition;
        }
        return null;
    }

    /// <summary>
    /// A style and its ancestors of the <c>w:type</c> token <paramref name="type"/> (<c>paragraph</c>, <c>character</c>,
    /// <c>table</c>, <c>numbering</c>) in override order, using the default style of the type only when no identifier
    /// is supplied. Missing styles, mismatched types and inheritance cycles end the chain.
    /// </summary>
    internal IEnumerable<OfficeXmlNode> StyleChainNodes(string? styleId, string type) {
        if (string.IsNullOrWhiteSpace(styleId)) styleId = DefaultStyleId(type);
        if (string.IsNullOrWhiteSpace(styleId)) yield break;

        var visited = new HashSet<string>(StringComparer.Ordinal);
        while (!string.IsNullOrWhiteSpace(styleId) && visited.Add(styleId!)) {
            StyleDefinition? definition = FindDefinition(styleId, type);
            if (definition == null) yield break;
            yield return definition.Node;
            styleId = definition.BasedOn;
        }
    }
}
