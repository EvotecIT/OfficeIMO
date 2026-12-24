namespace OfficeIMO.OpenDocument;

/// <summary>An XML-backed ordered or unordered ODT list.</summary>
public sealed partial class OdtList {
    private readonly OdtDocument _document;
    private readonly XElement _element;

    internal OdtList(OdtDocument document, XElement element) {
        _document = document;
        _element = element;
    }

    /// <summary>List items in source order.</summary>
    public IReadOnlyList<OdtListItem> Items => _element.Elements(OdfNamespaces.Text + "list-item")
        .Select(element => new OdtListItem(_document, element)).ToList();

    /// <summary>Adds an item containing one paragraph.</summary>
    public OdtListItem AddItem(string? text = null) {
        var paragraph = new XElement(OdfNamespaces.Text + "p");
        OdfTextCodec.Append(paragraph, text);
        var item = new XElement(OdfNamespaces.Text + "list-item", paragraph);
        _element.Add(item);
        _document.MarkPartDirty("content.xml");
        return new OdtListItem(_document, item);
    }
}

/// <summary>An XML-backed ODT list item.</summary>
[PowerForge.Fluent.Fluent]
public sealed class OdtListItem {
    private readonly OdtDocument _document;
    private readonly XElement _element;

    internal OdtListItem(OdtDocument document, XElement element) {
        _document = document;
        _element = element;
    }

    /// <summary>Number this item shows in an ordered list, restarting the count; null continues the list's count.</summary>
    public long? StartValue {
        get => long.TryParse((string?)_element.Attribute(OdfNamespaces.Text + "start-value"), NumberStyles.Integer, CultureInfo.InvariantCulture, out long start) && start >= 0 ? start : null;
        set {
            if (value < 0) throw new ArgumentOutOfRangeException(nameof(value));
            _element.SetAttributeValue(OdfNamespaces.Text + "start-value", value?.ToString(CultureInfo.InvariantCulture));
            _document.MarkPartDirty("content.xml");
        }
    }

    /// <summary>Paragraphs directly contained by this item.</summary>
    public IReadOnlyList<OdtParagraph> Paragraphs => _element.Elements()
        .Where(element => element.Name == OdfNamespaces.Text + "p" || element.Name == OdfNamespaces.Text + "h")
        .Select(element => new OdtParagraph(_document, element)).ToList();

    /// <summary>Adds another paragraph to this item.</summary>
    public OdtParagraph AddParagraph(string? text = null) {
        var paragraph = new XElement(OdfNamespaces.Text + "p");
        OdfTextCodec.Append(paragraph, text);
        _element.Add(paragraph);
        _document.MarkPartDirty("content.xml");
        return new OdtParagraph(_document, paragraph);
    }

    /// <summary>Adds a list nested one level below this item, after its paragraphs.</summary>
    /// <param name="ordered">True for a numbered list; false for bullets.</param>
    public OdtList AddList(bool ordered = false) {
        int level = OdtList.ContainingLists(_element).Count() + 1;
        string styleName = OdfListStyleStore.Create(_document, ordered, listLevel: Math.Min(10, level));
        var list = new XElement(OdfNamespaces.Text + "list", new XAttribute(OdfNamespaces.Text + "style-name", styleName));
        _element.Add(list);
        _document.MarkPartDirty("content.xml");
        return new OdtList(_document, list);
    }
}
