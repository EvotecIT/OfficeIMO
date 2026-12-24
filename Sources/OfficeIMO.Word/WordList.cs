using System.Globalization;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.OpenXml.Internal;
using OfficeIMO.Word.OpenXml;

namespace OfficeIMO.Word;

/// <summary>
/// Represents a collection of paragraphs formatted as a list and
/// exposes methods to manipulate the list's numbering and style.
/// </summary>
[PowerForge.Fluent.Fluent, PowerForge.Fluent.FluentScope]
public sealed partial class WordList : WordElement {
    private readonly WordDocument _document;
    // private readonly WordSection _section;
    private int _abstractId;
    internal int _numberId;
    internal int NumberId {
        get => _numberId;
        set => _numberId = value;
    }

    /// <summary>
    /// This provides a way to set items to be treated with heading style
    /// </summary>
    private readonly bool _isToc;

    private WordParagraph? _wordParagraph;
    private readonly bool _replaceInsertionAnchor;
    private readonly WordHeaderFooter? _headerFooter;
    private readonly OfficeXmlNode _tableCell;
    private OfficeXmlNode TableCell => _document.ReadRetainedNode(_tableCell);

    private readonly List<WordParagraph> _listItems = new();

    /// <summary>
    /// Indicates whether the list is treated as a Table of Contents (TOC).
    /// </summary>
    public bool IsToc {
        get {
            return ListItems
                .Select(paragraph => paragraph.Style?.ToString() ?? string.Empty)
                .Any(style => style.StartsWith("Heading", StringComparison.Ordinal));
        }
    }

    private WordElementFeed _itemStyles;
    private int _itemsInOnePart;
    private (OfficeXmlTree? Tree, int Version) _styleDefinitions;

    /// <summary>
    /// <see cref="IsToc"/> for the next item. While no item has a heading style, only styles set since the last call are
    /// read, so adding items one at a time doesn't check every earlier one again.
    /// </summary>
    private bool HasHeadingItem() {
        if (_listItems.Count == 0 || _listItems[_listItems.Count - 1].ParagraphNode.Tree is not { } tree) return IsToc;
        // Items in several parts, such as the body and a header, are all checked each time.
        if (_itemsInOnePart > _listItems.Count) _itemsInOnePart = 0;
        while (_itemsInOnePart < _listItems.Count && ReferenceEquals(_listItems[_itemsInOnePart].ParagraphNode.Tree, _listItems[0].ParagraphNode.Tree)) _itemsInOnePart++;
        if (_itemsInOnePart < _listItems.Count) return IsToc;
        string plain = GetListParagraphStyleId();
        // A renamed style can turn earlier items into headings.
        OfficeXmlTree? styles = WordRunFormatting.GetStylesRoot(_document).Tree;
        (OfficeXmlTree? Tree, int Version) definitions = (styles, styles?.Version ?? 0);
        if (!definitions.Equals(_styleDefinitions)) _itemStyles = default;
        _styleDefinitions = definitions;
        int first = _itemStyles.Advance(tree);
        bool changed = first == 0;
        for (int node = first; !changed && node < tree.NodeCount; node++)
            changed = tree.IsElement(node, WList, "pStyle") && new OfficeXmlNode(tree, node).WVal() != plain;
        if (!changed || !IsToc) return false;
        _itemStyles = default;
        return true;
    }

    /// <summary>
    /// Gets all the list items associated with this WordList.
    /// </summary>
    public IReadOnlyList<WordParagraph> ListItems {
        get {
            return _listItems;
        }
    }

    /// <summary>Gets or sets whether numbering restarts after a section break.</summary>
    public bool RestartNumberingAfterBreak {
        get => GetAbstractNum().Attr(WordXml.W15, "restartNumberingAfterBreak") is string value && value != "0";
        set {
            OfficeXmlNode definition = GetAbstractNum();
            if (definition.IsNone) return;

            EnsureRestartNumberingCompatibility(definition.Parent);
            WordXmlNodes.SetAttribute(definition, "w15", WordXml.W15, "restartNumberingAfterBreak", value ? "1" : "0");
            if (definition.Tree != null) _document._ownedModel?.MarkChanged();
        }
    }

    /// <summary>Gets the list's editable numbering definition.</summary>
    public WordListNumbering Numbering => new(GetAbstractNum(), _document);

    /// <summary>Gets or sets whether the numbering symbols are bold.</summary>
    public bool Bold {
        get => HasNumberingRunProperty("b");
        set => SetNumberingRunToggle(value, "b", "bCs");
    }

    /// <summary>Gets or sets the size of numbering symbols as a physical length.</summary>
    public OfficeLength? FontSize {
        get => FirstNumberingRunProperties.Child(WList, "sz").WInt32("val") is int halfPoints
            ? OfficeLength.Emus(halfPoints * 6350L) : null;
        set {
            string? halfPoints = value.HasValue
                ? checked((int)value.Value.ToHalfPoints()).ToString(CultureInfo.InvariantCulture)
                : null;
            EditNumberingRunProperties(properties => {
                properties.RemoveChildren(WList, "sz");
                properties.RemoveChildren(WList, "szCs");
                if (halfPoints == null) return;
                AppendNumberingElement(properties, "sz").SetAttribute(WList, "val", halfPoints);
                AppendNumberingElement(properties, "szCs").SetAttribute(WList, "val", halfPoints);
            }, create: halfPoints != null);
        }
    }

    /// <summary>Gets or sets the color of the numbering symbols. Null clears the directly assigned color.</summary>
    public OfficeColor? Color {
        get {
            OfficeXmlNode color = FirstNumberingRunProperties.Child(WList, "color");
            return color.IsNone ? null : WordRunColor.Read(color.Attribute(WList, "themeColor"),
                color.HasAttribute(WList, "themeTint"), color.HasAttribute(WList, "themeShade"), color.Attribute(WList, "val"));
        }
        set {
            string? rgb = value.HasValue ? WordRunColor.Resolve(value.Value, _document).ToRgbHex() : null;
            string? theme = value.HasValue ? WordRunColor.ThemeColorToken(value.Value) : null;
            EditNumberingRunProperties(properties => {
                properties.RemoveChildren(WList, "color");
                if (rgb == null) return;
                OfficeXmlNode color = AppendNumberingElement(properties, "color");
                color.SetAttribute(WList, "val", rgb);
                if (theme != null) color.SetAttribute(WList, "themeColor", theme);
            }, create: rgb != null);
        }
    }

    /// <summary>Gets or sets whether the numbering symbols are italicized.</summary>
    public bool Italic {
        get => HasNumberingRunProperty("i");
        set => SetNumberingRunToggle(value, "i", "iCs");
    }

    /// <summary>Gets or sets whether the numbering symbols are underlined.</summary>
    public bool Underline {
        get => UnderlineToken is { } style && style != WordUnderlineStyle.None;
        set => UnderlineToken = value ? (UnderlineToken is { } style && style != WordUnderlineStyle.None ? style : WordUnderlineStyle.Single) : WordUnderlineStyle.None;
    }

    /// <summary>Gets or sets the underline style; <see langword="null"/> removes the direct value.</summary>
    public OfficeTextDecorationStyle? UnderlineStyle {
        get => UnderlineToken is { } style ? WordTextFormattingMaps.ToOffice(style) : null;
        set => UnderlineToken = value == null ? null : WordTextFormattingMaps.ToWord(value.Value);
    }

    internal WordUnderlineStyle? UnderlineToken {
        get {
            string? token = FirstNumberingRunProperties.Child(WList, "u").Attribute(WList, "val");
            return token == null ? null : WordXmlEdits.Token(
                WordUnderlineStyleTokens.TryParse(token, out WordUnderlineStyle value), value, token);
        }
        set {
            string? token = value.HasValue ? WordUnderlineStyleTokens.ToToken(value.Value) : null;
            EditNumberingRunProperties(properties => WriteNumberingRunValue(properties, "u", token), create: token != null);
        }
    }

    /// <summary>Gets or sets whether the numbering symbols have a strikethrough.</summary>
    public bool Strikethrough {
        get => StrikethroughStyle != OfficeTextDecorationStyle.None;
        set {
            if (!value || !Strikethrough) StrikethroughStyle = value ? OfficeTextDecorationStyle.Single : OfficeTextDecorationStyle.None;
        }
    }

    /// <summary>Gets or sets the single, double or absent strike-through on numbering symbols.</summary>
    public OfficeTextDecorationStyle StrikethroughStyle {
        get => HasNumberingRunProperty("dstrike") ? OfficeTextDecorationStyle.Double
            : HasNumberingRunProperty("strike") ? OfficeTextDecorationStyle.Single : OfficeTextDecorationStyle.None;
        set {
            string? name = value switch {
                OfficeTextDecorationStyle.None => null,
                OfficeTextDecorationStyle.Single => "strike",
                OfficeTextDecorationStyle.Double => "dstrike",
                _ => throw new ArgumentOutOfRangeException(nameof(value))
            };
            EditNumberingRunProperties(properties => {
                properties.RemoveChildren(WList, "strike");
                properties.RemoveChildren(WList, "dstrike");
                if (name != null) AppendNumberingElement(properties, name);
            }, create: name != null);
        }
    }

    /// <summary>Gets or sets the font family of the numbering symbols.</summary>
    public string? FontFamily {
        get {
            string? name = FirstNumberingRunProperties.Child(WList, "rFonts").Attribute(WList, "ascii");
            return string.IsNullOrEmpty(name) ? null : name;
        }
        set => EditNumberingRunProperties(properties => {
            properties.RemoveChildren(WList, "rFonts");
            if (string.IsNullOrEmpty(value)) return;
            OfficeXmlNode fonts = AppendNumberingElement(properties, "rFonts");
            fonts.SetAttribute(WList, "ascii", value);
            fonts.SetAttribute(WList, "hAnsi", value);
        }, create: !string.IsNullOrEmpty(value));
    }

    /// <summary>Gets the built-in list style, or the custom style when the template is unknown.</summary>
    public WordListStyle Style => WordListStyles.MatchStyle(GetAbstractNum().Child(WList, "tmpl").Attribute(WList, "val"));

    /// <summary>
    /// Initializes a new instance of the <see cref="WordList"/> class.
    /// </summary>
    /// <param name="wordDocument">The Word document.</param>
    /// <param name="isToc">Indicates if the list should be treated as a TOC.</param>
    public WordList(WordDocument wordDocument, bool isToc = false) {
        _document = wordDocument;
        //_section = section;
        _isToc = isToc;
        // section.Lists.Add(this);
    }

    /// <summary>
    /// Initializes a new instance of the <see cref="WordList"/> class with a starting paragraph.
    /// </summary>
    /// <param name="wordDocument">The Word document.</param>
    /// <param name="paragraph">The starting paragraph.</param>
    /// <param name="isToc">Indicates if the list should be treated as a TOC.</param>
    public WordList(WordDocument wordDocument, WordParagraph paragraph, bool isToc = false) {
        _document = wordDocument;
        //_section = section;
        _isToc = isToc;
        _wordParagraph = paragraph;
        // section.Lists.Add(this);
    }

    /// <summary>
    /// Initializes a new instance of the <see cref="WordList"/> class with a specific number ID.
    /// </summary>
    /// <param name="wordDocument">The Word document.</param>
    /// <param name="numberId">The numbering ID.</param>
    public WordList(WordDocument wordDocument, int numberId) {
        _document = wordDocument;
        //  _section = section;
        _numberId = numberId;
        foreach (var p in _document.EnumerateAllParagraphs().Where(p => p.IsListItem && p._listNumberId == _numberId)) {
            p._list = this;
            _listItems.Add(p);
        }
    }

    /// <summary>Creates the list over items already resolved in document order, so building every list walks the paragraphs once.</summary>
    internal WordList(WordDocument wordDocument, int numberId, List<WordParagraph> items) {
        _document = wordDocument;
        _numberId = numberId;
        foreach (var p in items) {
            p._list = this;
            _listItems.Add(p);
        }
    }

    /// <summary>
    /// Initializes a new instance of the <see cref="WordList"/> class for headers and footers.
    /// </summary>
    /// <param name="wordDocument">The Word document.</param>
    /// <param name="headerFooter">The header or footer.</param>
    public WordList(WordDocument wordDocument, WordHeaderFooter headerFooter) {
        _document = wordDocument;
        _headerFooter = headerFooter;
    }

    /// <summary>
    /// Initializes a list that can append its first item directly to an empty table cell.
    /// </summary>
    internal WordList(
        WordDocument wordDocument,
        OfficeXmlNode tableCell,
        WordParagraph? insertionAnchor = null,
        bool replaceInsertionAnchor = false) {
        _document = wordDocument;
        _tableCell = wordDocument.TrackRetainedNode(tableCell);
        _wordParagraph = insertionAnchor;
        _replaceInsertionAnchor = replaceInsertionAnchor;
    }

}
