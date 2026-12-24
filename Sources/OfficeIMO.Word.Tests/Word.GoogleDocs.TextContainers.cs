using OfficeIMO.TestSupport;
using OfficeIMO.Word;
using OfficeIMO.Word.GoogleDocs;
using Xunit;

namespace OfficeIMO.Tests;

public sealed class GoogleDocsTextContainerTests {
    /// <summary>Endnotes become footnotes and nested tables become paragraphs of their cell; both are reported.</summary>
    [Fact]
    public void GoogleDocsBatch_KeepsTheTextOfEveryContainerExceptEquations() {
        using var stream = new MemoryStream(WordTextContainers.Create());
        using WordDocument document = WordDocument.Load(stream);

        GoogleDocsBatch batch = document.BuildGoogleDocsBatch();

        IEnumerable<GoogleDocsParagraph> paragraphs = batch.Requests.Concat(batch.Segments.SelectMany(segment => segment.Requests)).SelectMany(request => request switch {
            GoogleDocsInsertParagraphRequest paragraph => new[] { paragraph.Paragraph },
            GoogleDocsInsertTableRequest table => table.Table.Rows.SelectMany(row => row.Cells).SelectMany(cell => cell.Paragraphs),
            _ => Enumerable.Empty<GoogleDocsParagraph>()
        });
        string text = string.Join("\n", paragraphs.SelectMany(paragraph => paragraph.Runs)
            .SelectMany(run => new[] { run.Text }.Concat(run.Footnote?.Paragraphs.SelectMany(note => note.Runs).Select(note => note.Text) ?? Array.Empty<string>())));
        Assert.Equal(new[] { WordTextContainers.Equation }, WordTextContainers.Missing(text));
        // The cell after one that spans two columns belongs to the third column, where the new table keeps it after the merge.
        GoogleDocsTable merged = batch.Requests.OfType<GoogleDocsInsertTableRequest>().Select(request => request.Table).Single(table => table.RowCount == 2);
        Assert.Equal(3, merged.ColumnCount);
        Assert.Equal(new[] { 0, 2 }, merged.Rows[0].Cells.Select(cell => cell.ColumnIndex));
        Assert.Contains(batch.Report.Notices, notice => notice.Code == "DOCS.ENDNOTE.FLATTENED");
        Assert.Contains(batch.Report.Notices, notice => notice.Code == "DOCS.NESTED_TABLE.FLATTENED");
    }
}
