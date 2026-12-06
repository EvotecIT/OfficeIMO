using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.OpenXml.Internal;
using OfficeIMO.Word.OpenXml;

namespace OfficeIMO.Word;

/// <summary>Represents a repeating section content control within a paragraph.</summary>
[PowerForge.Fluent.Fluent]
public sealed class WordRepeatingSection : WordElement {
    private readonly WordDocument _document;
    private readonly OfficeXmlNode _node;
    internal OfficeXmlNode Node => _document.ReadRetainedNode(_node);

    internal WordRepeatingSection(WordDocument document, OfficeXmlNode node) {
        _document = document;
        _node = _document.TrackRetainedNode(node);
    }

    /// <summary>Gets the native text stored directly inside the control.</summary>
    public string? Text => WordStructuredDocumentTag.ReadText(Node);

    /// <summary>Gets the alias associated with this repeating section control.</summary>
    public string? Alias => WordStructuredDocumentTag.ReadAlias(Node);

    /// <summary>Gets or sets the tag value for this repeating section control.</summary>
    public string? Tag {
        get => WordStructuredDocumentTag.ReadTag(Node);
        set {
            if (value != null) {
                WordStructuredDocumentTag.WriteTag(_document, Node, value);
                return;
            }
            OfficeXmlNode properties = Node.GetOrPrependChild(WordXml.W, "sdtPr");
            WordXmlEdits.RemoveChild(properties, "tag");
            WordStructuredDocumentTag.MarkChanged(_document, Node);
        }
    }

    /// <summary>Gets the text values in the repeating-section items.</summary>
    public IReadOnlyList<string> TextItems => ReadItemTexts(Node);

    internal static IReadOnlyList<string> ReadItemTexts(OfficeXmlNode section) =>
        Items(section.WChild("sdtContent")).Select(item => string.Concat(TextElements(item).Select(WordParagraph.ReadVisibleText))).ToList();

    /// <summary>Replaces the repeating-section items with text values.</summary>
    /// <param name="values">Item text values. An empty sequence leaves one blank item so the control stays editable in Word.</param>
    [PowerForge.Fluent.FluentMutator]
    internal void SetTextItems(IEnumerable<string?> values) {
        ArgumentNullException.ThrowIfNull(values);
        string[] texts = values.Select(value => value ?? string.Empty).DefaultIfEmpty(string.Empty).ToArray();
        OfficeXmlNode content = WordStructuredDocumentTag.Child(Node, "sdtContent", create: true);
        List<OfficeXmlNode> oldItems = Items(content).ToList();
        OfficeXmlNode template = oldItems.FirstOrDefault(item => item.IsW("sdt") && TextElements(item).Any());
        OfficeXmlNode first = oldItems.Count == 0 ? default : oldItems[0];

        foreach (string text in texts) {
            OfficeXmlNode item = template.IsNone ? CreateItem(content) : template.Clone();
            WriteItemText(item, text);
            if (first.IsNone) WordParagraph.InsertBeforeTerminalExtension(content, item);
            else first.Parent.InsertBefore(item, first);
        }
        foreach (OfficeXmlNode item in oldItems) item.Remove();
        WordStructuredDocumentTag.MarkChanged(_document, Node);
    }

    /// <summary>Extracts the repeating-section text values for content-control form maps.</summary>
    public IReadOnlyList<string> ExtractValue() => TextItems;

    /// <summary>Removes the repeating section from the paragraph.</summary>
    public void Remove() => WordStructuredDocumentTag.Remove(_document, Node);

    internal static OfficeXmlNode CreateItem(OfficeXmlNode content) {
        OfficeXmlNode item = content.CreateElement(WordXml.W, "sdt");
        OfficeXmlNode properties = WordStructuredDocumentTag.Child(item, "sdtPr", create: true);
        properties.Append(properties.CreateElement(WordXml.W15, "repeatingSectionItem", "w15"));
        var itemContent = WordStructuredDocumentTag.Child(item, "sdtContent", create: true);
        WordStructuredDocumentTag.Child(itemContent, "r", create: true);
        return item;
    }

    private static IEnumerable<OfficeXmlNode> Items(OfficeXmlNode content) =>
        content.SelectedChildren().Where(child => child.Is(WordXml.W15, "repeatingSectionItem") ||
            (child.IsW("sdt") && child.WChild("sdtPr").Elements(WordXml.W15, "repeatingSectionItem").Any()));

    private static IEnumerable<OfficeXmlNode> TextElements(OfficeXmlNode item) =>
        WordFieldInventory.EnumerateFieldContent(item).Where(node => node.IsW("t"));

    private static void WriteItemText(OfficeXmlNode item, string value) {
        List<OfficeXmlNode> texts = TextElements(item).ToList();
        OfficeXmlNode destination;
        if (texts.Count == 0) {
            OfficeXmlNode run = WordStructuredDocumentTag.Child(
                WordStructuredDocumentTag.Child(item, "sdtContent", create: true), "r", create: true);
            destination = WordStructuredDocumentTag.Child(run, "t", create: true);
        } else {
            destination = texts[0];
            for (int index = 1; index < texts.Count; index++) texts[index].Remove();
        }
        destination.SetAttribute(OfficeXmlNamespaces.Xml, "space", "preserve");
        destination.SetInnerText(value);
    }
}
