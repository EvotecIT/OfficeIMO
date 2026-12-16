#if OFFICEIMO_WORD_ENGINE_ALIAS
extern alias WordEngine;
#endif
global using OfficeIMO.TestSupport.OpenXml;
#if OFFICEIMO_WORD_ENGINE_ALIAS
using OfficeXmlNode = WordEngine::OfficeIMO.OpenXml.Internal.OfficeXmlNode;
using OfficeXmlAttribute = WordEngine::OfficeIMO.OpenXml.Internal.OfficeXmlAttribute;
#endif
using System.Text;
using DocumentFormat.OpenXml;
using OfficeIMO.OpenXml.Internal;
using OfficeIMO.Word;
using OfficeIMO.Word.OpenXml;
using W = DocumentFormat.OpenXml.Wordprocessing;

namespace OfficeIMO.TestSupport.OpenXml;

/// <summary>
/// Reads and edits the markup of one element a Word wrapper holds (a paragraph, its run, a table, a row, a cell, a
/// table of contents) without moving the document onto the Open XML SDK. Reads return a detached copy parsed into the
/// SDK types while the document is on OfficeIMO's own package, the live element once it is on the SDK; edits go through
/// <c>Edit</c>, which writes the changed markup back and keeps the element's identity.
/// </summary>
internal static class WordNodeXml {
    internal static W.Paragraph Xml(this WordParagraph paragraph) => Read<W.Paragraph>(paragraph.ParagraphNode);

    /// <summary>The paragraph's own run, or null when it wraps none.</summary>
    internal static W.Run? RunXml(this WordParagraph paragraph) {
        OfficeXmlNode run = paragraph.InlineRunNode;
        return run.Exists ? Read<W.Run>(run) : null;
    }

    internal static W.Table Xml(this WordTable table) => Read<W.Table>(table.TableNode);

    internal static W.TableRow Xml(this WordTableRow row) => Read<W.TableRow>(row.RowNode);

    internal static W.TableCell Xml(this WordTableCell cell) => Read<W.TableCell>(cell.CellNode);

    internal static W.SdtBlock Xml(this WordTableOfContents tableOfContent) => Read<W.SdtBlock>(tableOfContent.SdtNode);

    internal static W.Header Xml(this WordHeader header) => Read<W.Header>(header.StoryRoot);

    internal static W.Footer Xml(this WordFooter footer) => Read<W.Footer>(footer.StoryRoot);

    internal static void Edit(this WordHeader header, WordDocument document, Action<W.Header> edit) =>
        Edit(document, header.StoryRoot, edit);

    internal static void Edit(this WordFooter footer, WordDocument document, Action<W.Footer> edit) =>
        Edit(document, footer.StoryRoot, edit);

    internal static void Edit(this WordParagraph paragraph, Action<W.Paragraph> edit) =>
        Edit(paragraph._document, paragraph.ParagraphNode, edit);

    internal static void EditRun(this WordParagraph paragraph, Action<W.Run> edit) {
        OfficeXmlNode run = paragraph.InlineRunNode;
        if (!run.Exists) throw new InvalidOperationException("The paragraph has no run.");
        Edit(paragraph._document, run, edit);
    }

    internal static void Edit(this WordTable table, Action<W.Table> edit) => Edit(table.Document, table.TableNode, edit);

    internal static void Edit(this WordTableRow row, Action<W.TableRow> edit) => Edit(row.Parent.Document, row.RowNode, edit);

    internal static void Edit(this WordTableCell cell, Action<W.TableCell> edit) => Edit(cell.Document, cell.CellNode, edit);

    internal static void Edit(this WordTableOfContents tableOfContent, Action<W.SdtBlock> edit) =>
        Edit(tableOfContent.Document, tableOfContent.SdtNode, edit);

    /// <summary>A detached copy of the element, as the SDK types parse it.</summary>
    internal static T Read<T>(OfficeXmlNode node) where T : OpenXmlCompositeElement {
        if (!node.Exists) throw new InvalidOperationException("There is no element to read.");
        return Parse<T>(node);
    }

    /// <summary>Applies <paramref name="edit"/> to the element and writes the result back, keeping its identity.</summary>
    internal static void Edit<T>(WordDocument document, OfficeXmlNode node, Action<T> edit) where T : OpenXmlCompositeElement {
        if (!node.Exists) throw new InvalidOperationException("There is no element to edit.");
        if (document._ownedModel is { } model) WordOwnedEdits.PrepareBodyEdit(model);
        WordPartXml.EditNode(document, node, _ => Parse<T>(node), edit);
    }

    /// <summary>
    /// The document's element that sits where <paramref name="element"/> sits under <paramref name="copyRoot"/>, a copy
    /// of the element read at <paramref name="liveRoot"/>. Comments and processing instructions are not counted.
    /// </summary>
    internal static OfficeXmlNode Locate(OfficeXmlNode liveRoot, OpenXmlElement copyRoot, OpenXmlElement element) {
        var path = new Stack<int>();
        for (OpenXmlElement current = element; !ReferenceEquals(current, copyRoot);) {
            OpenXmlElement parent = current.Parent ?? throw new ArgumentException("The element is not under the copied root.", nameof(element));
            OpenXmlElement child = current;
            path.Push(parent.Elements().Where(item => item is not OpenXmlMiscNode).TakeWhile(item => !ReferenceEquals(item, child)).Count());
            current = parent;
        }
        OfficeXmlNode node = liveRoot;
        foreach (int index in path) {
            node = node.FirstChild;
            for (int step = 0; step < index; step++) node = node.NextSibling;
            if (!node.Exists) throw new InvalidOperationException("The document no longer matches the copy.");
        }
        return node;
    }

    /// <summary>Wraps the document's paragraph (and run) that sit where the copied ones sit under <paramref name="copyRoot"/>.</summary>
    internal static WordParagraph Paragraph(WordDocument document, OfficeXmlNode liveRoot, OpenXmlElement copyRoot, W.Paragraph paragraph, W.Run? run = null) =>
        WordParagraph.Wrap(document, Locate(liveRoot, copyRoot, paragraph), run == null ? default : Locate(liveRoot, copyRoot, run));

    /// <summary>A detached owned element parsed from markup built with the SDK types.</summary>
    internal static OfficeXmlNode Node(OpenXmlElement element) => WordMathMarkup.ParseFragment(element.OuterXml);

    /// <summary>
    /// The owned node for <paramref name="element"/> inside one parse of its whole SDK tree, so elements from the
    /// same tree keep their owned ancestry. Boxed for callers that reach engine internals by reflection.
    /// </summary>
    internal static object NodeInTree(OpenXmlElement element) {
        OpenXmlElement root = element;
        while (root.Parent != null) root = root.Parent;
        var live = (OfficeXmlNode)ParsedTrees.GetValue(root, item => Node(item));
        return Locate(live, root, element);
    }

    private static readonly System.Runtime.CompilerServices.ConditionalWeakTable<OpenXmlElement, object> ParsedTrees = new();

    private static T Parse<T>(OfficeXmlNode node) where T : OpenXmlCompositeElement =>
        (T)Activator.CreateInstance(typeof(T), Encoding.UTF8.GetString(node.OuterXml()))!;
}
