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

    /// <summary>
    /// Gets the text values in the repeating-section items. Text in controls and tables inside an item counts only when the
    /// item has no text of its own.
    /// </summary>
    public IReadOnlyList<string> TextItems => Items(Node.WChild("sdtContent")).Select(ReadItemText).ToList();

    /// <summary>The visible text of every item, including the text of controls and tables inside it, for converters.</summary>
    internal static IReadOnlyList<string> ReadVisibleItemTexts(OfficeXmlNode section) =>
        Items(section.WChild("sdtContent")).Select(item => JoinText(AllTextElements(item))).ToList();

    private static string ReadItemText(OfficeXmlNode item) {
        List<OfficeXmlNode> own = OwnTextElements(item);
        return JoinText(own.Count > 0 ? own : AllTextElements(item));
    }

    private static string JoinText(IEnumerable<OfficeXmlNode> texts) => string.Concat(texts.Select(WordParagraph.ReadVisibleText));

    /// <summary>
    /// Writes text values to the items in order. Items that are there keep their controls, tables and pictures, missing ones
    /// are added as copies, and surplus ones are removed.
    /// </summary>
    /// <param name="values">Item text values. An empty sequence leaves one blank item so the control stays editable in Word.</param>
    [PowerForge.Fluent.FluentMutator]
    internal void SetTextItems(IEnumerable<string?> values) {
        ArgumentNullException.ThrowIfNull(values);
        string[] texts = values.Select(value => value ?? string.Empty).DefaultIfEmpty(string.Empty).ToArray();
        OfficeXmlNode content = WordStructuredDocumentTag.Child(Node, "sdtContent", create: true);
        List<OfficeXmlNode> oldItems = Items(content).ToList();
        List<OfficeXmlNode> items = oldItems.Where(item => item.IsW("sdt")).ToList();
        // Documents from earlier versions hold the section inside a paragraph, so its items have no paragraphs of their own.
        bool inline = !WordStructuredDocumentTag.IsBlockNode(Node);
        if (items.Count == 0) {
            OfficeXmlNode created = CreateItem(_document, content, inline ? default : content);
            items.Add(oldItems.Count == 0 ? WordParagraph.InsertBeforeTerminalExtension(content, created) : content.InsertBefore(created, oldItems[0]));
        }
        OfficeXmlNode template = items.FirstOrDefault(item => OwnTextElements(item).Count > 0);
        if (template.IsNone) template = items[0];
        while (items.Count < texts.Length) {
            OfficeXmlNode item = template.Clone();
            RemoveIdentities(item);
            items.Add(content.InsertBefore(item, items[items.Count - 1].NextSibling));
        }
        for (int index = 0; index < texts.Length; index++) WriteItemText(items[index], texts[index], inline);
        var kept = new HashSet<OfficeXmlNode>(items.Take(texts.Length));
        foreach (OfficeXmlNode item in oldItems) if (!kept.Contains(item)) item.Remove();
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

    private static IEnumerable<OfficeXmlNode> AllTextElements(OfficeXmlNode item) =>
        WordFieldInventory.EnumerateFieldContent(item).Where(node => node.IsW("t"));

    /// <summary>
    /// The text that belongs to the item itself, without controls, tables and text boxes inside it. An item that repeats
    /// table rows or cells has its text in the first cell.
    /// </summary>
    private static List<OfficeXmlNode> OwnTextElements(OfficeXmlNode item) {
        OfficeXmlNode cell = FirstOwnCell(item);
        return AllTextElements(item).Where(text => IsOwnContent(text, item) &&
            (cell.IsNone || text.Ancestors().TakeWhile(ancestor => ancestor != item).Contains(cell))).ToList();
    }

    private static OfficeXmlNode FirstOwnCell(OfficeXmlNode item) =>
        WordFieldInventory.EnumerateFieldContent(item).FirstOrDefault(node => node.IsW("tc") && IsOwnContent(node, item));

    private static bool IsOwnContent(OfficeXmlNode node, OfficeXmlNode item) =>
        !node.Ancestors().TakeWhile(ancestor => ancestor != item)
            .Any(ancestor => ancestor.NamespaceId == WordXml.W && ancestor.LocalName is "sdt" or "tbl" or "txbxContent");

    private static void WriteItemText(OfficeXmlNode item, string value, bool inline) {
        // Text that is already there keeps its runs, fields and formatting.
        if (value == ReadItemText(item)) return;
        List<OfficeXmlNode> texts = OwnTextElements(item);
        if (texts.Count == 0 && value.Length == 0) return;
        OfficeXmlNode destination;
        if (texts.Count == 0) {
            OfficeXmlNode content = FirstOwnCell(item);
            if (content.IsNone) content = WordStructuredDocumentTag.Child(item, "sdtContent", create: true);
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
