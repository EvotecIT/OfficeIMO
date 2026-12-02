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

    internal static W.SdtBlock Xml(this WordTableOfContent tableOfContent) => Read<W.SdtBlock>(tableOfContent.SdtNode);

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

    internal static void Edit(this WordTableOfContent tableOfContent, Action<W.SdtBlock> edit) =>
        Edit(tableOfContent.Document, tableOfContent.SdtNode, edit);

    /// <summary>The element as the SDK types parse it: the live element on the SDK, a detached copy otherwise.</summary>
    internal static T Read<T>(OfficeXmlNode node) where T : OpenXmlCompositeElement {
        if (node.SdkElement is T live) return live;
        if (!node.Exists) throw new InvalidOperationException("There is no element to read.");
        return Parse<T>(node);
    }

    /// <summary>Applies <paramref name="edit"/> to the element and writes the result back, keeping its identity.</summary>
    internal static void Edit<T>(WordDocument document, OfficeXmlNode node, Action<T> edit) where T : OpenXmlCompositeElement {
        if (node.SdkElement is T live) {
            edit(live);
            return;
        }
        if (!node.Exists) throw new InvalidOperationException("There is no element to edit.");
        if (document._ownedModel is { } model) WordOwnedEdits.PrepareBodyEdit(model);
        WordPartXml.EditNode(document, node, _ => Parse<T>(node), edit);
    }

    private static T Parse<T>(OfficeXmlNode node) where T : OpenXmlCompositeElement =>
        (T)Activator.CreateInstance(typeof(T), Encoding.UTF8.GetString(node.OuterXml()))!;
}
