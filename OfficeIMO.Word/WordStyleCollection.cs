using System.Collections;
using OfficeIMO.Word.OpenXml;

namespace OfficeIMO.Word;

/// <summary>
/// The styles defined in one <see cref="WordDocument"/>: list, inspect, create, change, remove and import
/// paragraph, character and table styles. Every change is made in the document's own style definitions.
/// </summary>
public sealed partial class WordStyleCollection : IEnumerable<WordStyle> {
    private readonly WordDocument _document;

    internal WordStyleCollection(WordDocument document) {
        _document = document;
    }

    /// <summary>Gets the number of styles the document defines.</summary>
    public int Count => (_document._ownedModel ?? _document.DisposedReadModel)?.Styles.Count ?? WordStyleCatalog.For(_document).Count;

    /// <summary>Gets a style by identifier.</summary>
    /// <exception cref="KeyNotFoundException">The document defines no style with this identifier.</exception>
    public WordStyle this[string styleId] => FindById(styleId)
        ?? throw new KeyNotFoundException($"The document defines no style with the identifier '{styleId}'.");

    /// <summary>Finds a style by identifier, or by name when no identifier matches. Names ignore case.</summary>
    /// <returns>The style, or <see langword="null"/> when the document defines none.</returns>
    public WordStyle? Get(string styleIdOrName) {
        ArgumentNullException.ThrowIfNull(styleIdOrName);
        return FindById(styleIdOrName) ?? FindByName(styleIdOrName);
    }

    /// <summary>Returns whether the document defines a style with this identifier.</summary>
    public bool Contains(string styleId) => (_document._ownedModel ?? _document.DisposedReadModel)?.Styles.Contains(styleId) ?? WordStyleCatalog.For(_document).Contains(styleId);

    /// <summary>Adds a paragraph style, based on the document's default paragraph style.</summary>
    /// <param name="styleId">The identifier paragraphs store to use the style.</param>
    /// <param name="name">The name shown in Word; defaults to <paramref name="styleId"/>.</param>
    /// <returns>The new style, ready to configure.</returns>
    /// <exception cref="ArgumentException">The identifier or name is already in use.</exception>
    public WordStyle AddParagraphStyle(string styleId, string? name = null) => Add("paragraph", styleId, name);

    /// <summary>Adds a character style, based on the document's default character style.</summary>
    /// <inheritdoc cref="AddParagraphStyle(string, string?)"/>
    public WordStyle AddCharacterStyle(string styleId, string? name = null) => Add("character", styleId, name);

    /// <summary>Adds a table style, based on the document's default table style.</summary>
    /// <inheritdoc cref="AddParagraphStyle(string, string?)"/>
    public WordStyle AddTableStyle(string styleId, string? name = null) => Add("table", styleId, name);

    /// <summary>
    /// Returns the document's definition of a built-in paragraph style, adding OfficeIMO's definition first when
    /// the document has none. A definition the document already has is never replaced.
    /// </summary>
    public WordStyle GetOrAdd(WordParagraphStyles style) {
        if (style == WordParagraphStyles.Custom) throw new ArgumentException("Custom is a placeholder, not a style.", nameof(style));
        // A localized template defines built-in styles under translated identifiers and the built-in name.
        return GetOrAddLibraryStyle(_document.UseBuiltInStyle(style.ToStringStyle()));
    }

    /// <summary>
    /// Returns the document's definition of a built-in table style, adding OfficeIMO's definition first when
    /// the document has none. A definition the document already has is never replaced.
    /// </summary>
    public WordStyle GetOrAdd(WordTableStyle style) => GetOrAddLibraryStyle(WordTableStyles.GetStyleId(style));

    /// <summary>
    /// Removes a style. Content that used it falls back to the default style, styles based on it inherit from its
    /// base style instead, and next-style, linked-style and list-level references to it are removed.
    /// </summary>
    /// <returns><see langword="true"/> when the style existed and was removed.</returns>
    /// <exception cref="InvalidOperationException">The style is the default style of its type.</exception>
    public bool Remove(string styleId) {
        if (_document.IsDisposed) return false;
        OfficeXmlNode styles = _document.GetStyleDefinitionsRoot();
        OfficeXmlNode style = default;
        foreach (OfficeXmlNode candidate in styles.Children(WordXml.W, "style")) {
            if (candidate.WAttr("styleId") == styleId) {
                style = candidate;
                break;
            }
        }
        if (style.IsNone) return false;
        if (_document.FileOpenAccess == FileAccess.Read) throw new InvalidOperationException("A read-only document's styles cannot be changed.");
        if (WordXml.ParseOnOff(style.WAttr("default")) == true) {
            string kind = style.WAttr("type") switch {
                "character" => "character",
                "table" => "table",
                "numbering" => "numbering",
                _ => "paragraph"
            };
            throw new InvalidOperationException($"'{styleId}' is the default {kind} style and cannot be removed.");
        }

        string? parent = style.WChild("basedOn").WVal();
        foreach (OfficeXmlNode definition in styles.Children(WordXml.W, "style")) {
            if (definition == style) continue;
            OfficeXmlNode basedOn = definition.WChild("basedOn");
            if (basedOn.WVal() == styleId) {
                if (parent == null) basedOn.Remove();
                else basedOn.SetAttribute(WordXml.W, "val", parent);
            }
            OfficeXmlNode next = definition.WChild("next");
            if (next.WVal() == styleId) next.Remove();
            OfficeXmlNode linked = definition.WChild("link");
            if (linked.WVal() == styleId) linked.Remove();
        }
        style.Remove();
        _document.InvalidateBuiltInStyleIndex();
        _document.MarkStyleDefinitionsEdited();

        if (WordPackageView.For(_document).Main is { } main) {
            foreach (OfficeXmlNode root in EnumerateContentNodes(main)) {
                foreach (OfficeXmlNode reference in root.DescendantElements(excludeUnknownContent: true)
                    .Where(node => IsStyleReference(node) && node.WVal() == styleId).ToList()) {
                    reference.Remove();
                }
            }
        }
        return true;
    }

    /// <summary>Returns an enumerator over the document's styles in document order.</summary>
    public IEnumerator<WordStyle> GetEnumerator() => Definitions.Select(style => new WordStyle(_document, style)).GetEnumerator();

    IEnumerator IEnumerable.GetEnumerator() => GetEnumerator();

    private IEnumerable<OfficeXmlNode> Definitions => _document.GetStyleDefinitionsRoot().ModelChildren("style");

    /// <summary>
    /// The streamed catalog of a read-only document, whose styles can never change, so finding one style does not
    /// load the styles part. An editable document's styles stay bound to its loaded definitions.
    /// </summary>
    private WordStyleCatalog? ReadOnlyCatalog =>
        _document._ownedModel == null && !_document.IsDisposed && _document.FileOpenAccess == FileAccess.Read && WordStyleCatalog.For(_document) is { IsStreamed: true } catalog ? catalog : null;

    internal WordStyle? FindById(string styleId) {
        OfficeXmlNode style = ReadOnlyCatalog is { } catalog
            ? catalog.FindNodeById(styleId)
            : Definitions.FirstOrDefault(definition => string.Equals(definition.WAttr("styleId"), styleId, StringComparison.Ordinal));
        return style.IsNone ? null : new WordStyle(_document, style);
    }

    internal WordStyle? FindByName(string name) {
        string trimmed = name.Trim();
        OfficeXmlNode style = ReadOnlyCatalog is { } catalog
            ? catalog.FindNodeByName(trimmed)
            : Definitions.FirstOrDefault(definition =>
                string.Equals(definition.ModelChild("name").WVal()?.Trim(), trimmed, StringComparison.OrdinalIgnoreCase));
        return style.IsNone ? null : new WordStyle(_document, style);
    }

    private OfficeXmlNode EnsureStyles() {
        if (_document.FileOpenAccess == FileAccess.Read) throw new InvalidOperationException("A read-only document's styles cannot be changed.");
        OfficeXmlNode root = _document.GetStyleDefinitionsRoot(create: true);
        if (root.IsNone) throw new InvalidDataException("The styles part has no WordprocessingML styles root.");
        return root;
    }

    private WordStyle Add(string type, string styleId, string? name) {
        ArgumentException.ThrowIfNullOrWhiteSpace(styleId);
        string displayName = string.IsNullOrWhiteSpace(name) ? styleId : name!;
        OfficeXmlNode styles = EnsureStyles();
        if (Contains(styleId)) throw new ArgumentException($"The document already has a style with the identifier '{styleId}'.", nameof(styleId));
        if (FindByName(displayName) != null) throw new ArgumentException($"The document already has a style named '{displayName}'.", nameof(name));

        const int W = WordXml.W;
        OfficeXmlNode style = styles.CreateElement(W, "style");
        style.SetAttribute(W, "type", type);
        style.SetAttribute(W, "styleId", styleId);
        style.SetAttribute(W, "customStyle", "true");
        AppendValue(style, "name", displayName);
        // Word bases new styles on the default style of their type.
        string? baseId = Definitions.FirstOrDefault(definition =>
            definition.WAttr("type") == type && WordXml.ParseOnOff(definition.WAttr("default")) == true).WAttr("styleId");
        if (baseId != null) AppendValue(style, "basedOn", baseId);
        if (type == "paragraph") AppendValue(style, "next", styleId);
        if (type != "table") style.Append(style.CreateElement(W, "qFormat"));
        style = styles.Append(style);
        _document.InvalidateBuiltInStyleIndex();
        _document.MarkStyleDefinitionsEdited();
        return new WordStyle(_document, style);

        static void AppendValue(OfficeXmlNode parent, string localName, string value) =>
            parent.Append(parent.CreateElement(W, localName)).SetAttribute(W, "val", value);
    }
    private WordStyle GetOrAddLibraryStyle(string styleId) {
        EnsureStyles();
        WordInlineStyles.Ensure(_document, styleId);
        return FindById(styleId) ?? throw new InvalidOperationException($"OfficeIMO has no definition of '{styleId}'.");
    }

    internal static IEnumerable<OfficeXmlNode> EnumerateContentNodes(WordPartView main) {
        if (main.Root.Exists) yield return main.Root;
        foreach (WordPartView header in main.Parts(WordPackageView.HeaderRelationshipType)) {
            if (header.Root.Exists) yield return header.Root;
        }
        foreach (WordPartView footer in main.Parts(WordPackageView.FooterRelationshipType)) {
            if (footer.Root.Exists) yield return footer.Root;
        }
        foreach (string type in SingleStoryRelationships) {
            if (main.FirstPart(type) is { Root: { Exists: true } root }) yield return root;
        }
    }

    private static readonly string[] SingleStoryRelationships = {
        WordPackageView.FootnotesRelationshipType, WordPackageView.EndnotesRelationshipType,
        WordPackageView.CommentsRelationshipType, WordPackageView.NumberingRelationshipType
    };

    private static bool IsStyleReference(OfficeXmlNode node) {
        if (node.NamespaceId != WordXml.W) return false;
        return node.LocalName switch {
            "pStyle" => node.Parent.Is(WordXml.W, "pPr") || node.Parent.Is(WordXml.W, "lvl"),
            "rStyle" => node.Parent.Is(WordXml.W, "rPr"),
            "tblStyle" => node.Parent.Is(WordXml.W, "tblPr"),
            _ => false
        };
    }
}
