using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.OpenXml.Internal;
using OfficeIMO.Word.OpenXml;
using System.Globalization;

namespace OfficeIMO.Word;

/// <summary>Represents a repeating section content control, which repeats whole paragraphs.</summary>
[PowerForge.Fluent.Fluent]
public sealed class WordRepeatingSection : WordElement {
    private readonly WordDocument _document;
    private readonly OfficeXmlNode _node;
    internal OfficeXmlNode Node => _document.ReadRetainedNode(_node);

    internal WordRepeatingSection(WordDocument document, OfficeXmlNode node) {
        _document = document;
        _node = _document.TrackRetainedNode(node);
    }

    /// <summary>Gets the native text stored directly inside the control, outside its items.</summary>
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
        // Documents from earlier versions hold the section inside a paragraph, so its items have no paragraphs of their own.
        bool inline = !WordStructuredDocumentTag.IsBlockNode(Node);
        if (template.IsNone) template = oldItems.FirstOrDefault(item => item.IsW("sdt"));
        if (template.IsNone) {
            template = CreateItem(_document, content, default);
            template = oldItems.Count == 0 ? WordParagraph.InsertBeforeTerminalExtension(content, template) : content.InsertBefore(template, oldItems[0]);
        }
        // The template stays as the first item, so handles to its paragraph keep working.
        OfficeXmlNode last = template;
        for (int index = 1; index < texts.Length; index++) {
            OfficeXmlNode item = template.Clone();
            RemoveIdentities(item);
            WriteItemText(item, texts[index], inline);
            last = content.InsertBefore(item, last.NextSibling);
        }
        WriteItemText(template, texts[0], inline);
        foreach (OfficeXmlNode item in oldItems) if (item != template) item.Remove();
        WordStructuredDocumentTag.MarkChanged(_document, Node);
    }

    /// <summary>
    /// Bookmarks, comments, notes, permissions and tracked moves belong to one place in the document, so they stay with
    /// the original item. Controls and drawings in the copy get ids of their own.
    /// </summary>
    private void RemoveIdentities(OfficeXmlNode copy) {
        _document.AssignNewSdtIds(copy);
        WordDrawingIdAllocator.Reassign(_document, copy);
        foreach (OfficeXmlNode node in WordFieldInventory.EnumerateFieldContent(copy, reserveInactiveCompatibilityIds: true).ToList()) {
            if (node.NamespaceId != WordXml.W) continue;
            if (node.LocalName is "p" or "tr") {
                WordXmlNodes.RemoveAttribute(node, WordXml.W14, "paraId");
                WordXmlNodes.RemoveAttribute(node, WordXml.W14, "textId");
            } else if (node.LocalName is "bookmarkStart" or "bookmarkEnd" or "commentRangeStart" or "commentRangeEnd" or "permStart" or "permEnd"
                or "moveFromRangeStart" or "moveFromRangeEnd" or "moveToRangeStart" or "moveToRangeEnd") {
                node.Remove();
            } else if (node.LocalName is "commentReference" or "footnoteReference" or "endnoteReference") {
                OfficeXmlNode run = node.Parent;
                node.Remove();
                if (run.IsW("r") && run.Elements().All(child => child.IsW("rPr"))) run.Remove();
            }
        }
    }

    /// <summary>Removes the repeating section and its items.</summary>
    public void Remove() => WordStructuredDocumentTag.Remove(_document, Node);

    /// <summary>Creates an item; with <paramref name="format"/> it holds a paragraph formatted like that one, otherwise no content yet.</summary>
    internal static OfficeXmlNode CreateItem(WordDocument document, OfficeXmlNode content, OfficeXmlNode format) {
        OfficeXmlNode item = content.CreateElement(WordXml.W, "sdt");
        OfficeXmlNode properties = WordStructuredDocumentTag.Child(item, "sdtPr", create: true);
        WordStructuredDocumentTag.Child(properties, "id", create: true)
            .SetAttribute(WordXml.W, "val", document.GenerateSdtId().ToString(CultureInfo.InvariantCulture));
        properties.Append(properties.CreateElement(WordXml.W15, "repeatingSectionItem", "w15"));
        OfficeXmlNode itemContent = WordStructuredDocumentTag.Child(item, "sdtContent", create: true);
        if (format.IsNone) return item;
        OfficeXmlNode paragraph = WordStructuredDocumentTag.Child(itemContent, "p", create: true);
        OfficeXmlNode paragraphProperties = format.WChild("pPr");
        if (paragraphProperties.Exists) paragraph.Append(paragraphProperties.Clone()).RemoveChildren(WordXml.W, "sectPr");
        return item;
    }

    internal static IEnumerable<OfficeXmlNode> Items(OfficeXmlNode content) =>
        content.SelectedChildren().Where(child => child.Is(WordXml.W15, "repeatingSectionItem") ||
            (child.IsW("sdt") && child.WChild("sdtPr").Elements(WordXml.W15, "repeatingSectionItem").Any()));

    private static IEnumerable<OfficeXmlNode> TextElements(OfficeXmlNode item) =>
        WordFieldInventory.EnumerateFieldContent(item).Where(node => node.IsW("t"));

    private static void WriteItemText(OfficeXmlNode item, string value, bool inline) {
        List<OfficeXmlNode> texts = TextElements(item).ToList();
        OfficeXmlNode destination;
        if (texts.Count == 0) {
            OfficeXmlNode content = WordStructuredDocumentTag.Child(item, "sdtContent", create: true);
            if (!inline) content = WordStructuredDocumentTag.Child(content, "p", create: true);
            OfficeXmlNode run = WordStructuredDocumentTag.Child(content, "r", create: true);
            destination = WordStructuredDocumentTag.Child(run, "t", create: true);
        } else {
            destination = texts[0];
            for (int index = 1; index < texts.Count; index++) texts[index].Remove();
        }
        destination.SetAttribute(OfficeXmlNamespaces.Xml, "space", "preserve");
        destination.SetInnerText(value);
    }
}
