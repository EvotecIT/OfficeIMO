using System.Text;
using DocumentFormat.OpenXml.Packaging;
using OfficeIMO.Word;
using W = DocumentFormat.OpenXml.Wordprocessing;

namespace OfficeIMO.Tests;

/// <summary>
/// Changes and reads a Word fixture's markup through a copy of its package, so the document under test stays on
/// OfficeIMO's own package.
/// </summary>
internal static class WordPackageFixture {
    /// <summary>Saves the document, applies <paramref name="edit"/> to the saved package and loads the result.</summary>
    internal static WordDocument Edit(WordDocument document, Action<WordprocessingDocument> edit) {
        using var stream = new MemoryStream();
        byte[] bytes = document.ToBytes();
        stream.Write(bytes, 0, bytes.Length);
        using (WordprocessingDocument package = WordprocessingDocument.Open(stream, true)) edit(package);
        return WordDocument.Load(new MemoryStream(stream.ToArray()));
    }

    /// <summary>Reads the document's current package without opening it on the SDK.</summary>
    internal static T Read<T>(WordDocument document, Func<WordprocessingDocument, T> read) {
        using WordprocessingDocument package = WordprocessingDocument.Open(new MemoryStream(document.CurrentPackageBytes()), false);
        return read(package);
    }

    internal static W.Body Body(WordprocessingDocument package) => package.MainDocumentPart!.Document!.Body!;

    internal static W.Styles Styles(WordprocessingDocument package) => package.MainDocumentPart!.StyleDefinitionsPart!.Styles!;

    /// <summary>A detached copy of the paragraph's markup.</summary>
    internal static W.Paragraph Xml(WordParagraph paragraph) => new(Encoding.UTF8.GetString(paragraph.ParagraphNode.OuterXml()));

    /// <summary>A detached copy of the table's markup.</summary>
    internal static W.Table Xml(WordTable table) => new(Encoding.UTF8.GetString(table.TableNode.OuterXml()));
}
