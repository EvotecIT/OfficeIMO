using OfficeIMO.TestSupport;
using OfficeIMO.Word;
using OfficeIMO.Word.GoogleDocs;
using Xunit;

namespace OfficeIMO.Tests;

public sealed class GoogleDocsTextContainerTests {
    /// <summary>Endnotes become footnotes and nested tables become paragraphs of their cell; both are reported.</summary>
    [Fact]
    public void GoogleDocsBatch_KeepsTheTextOfEveryContainer() {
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
        Assert.Empty(WordTextContainers.Missing(text));
        Assert.Contains(batch.Report.Notices, notice => notice.Code == "DOCS.EQUATION.FLATTENED");
        // The cell after one that spans two columns belongs to the third column, where the new table keeps it after the merge.
        GoogleDocsTable merged = batch.Requests.OfType<GoogleDocsInsertTableRequest>().Select(request => request.Table).Single(table => table.RowCount == 2);
        Assert.Equal(3, merged.ColumnCount);
        Assert.Equal(new[] { 0, 2 }, merged.Rows[0].Cells.Select(cell => cell.ColumnIndex));
        Assert.Contains(batch.Report.Notices, notice => notice.Code == "DOCS.ENDNOTE.FLATTENED");
        Assert.Contains(batch.Report.Notices, notice => notice.Code == "DOCS.NESTED_TABLE.FLATTENED");
        Assert.Equal(1, Assert.Single(batch.Segments).TableCount);
    }

    [Fact]
    public void GoogleDocsBatch_KeepsThePictureOfAnInlinePictureControl() {
        using WordDocument document = WordDocument.Create();
        document.AddParagraph("Logo: ").AddPictureControl(Path.Combine(AppContext.BaseDirectory, "Images", "EvotecLogo.png"), tag: "Logo");

        GoogleDocsParagraph paragraph = Assert.Single(document.BuildGoogleDocsBatch().Requests.OfType<GoogleDocsInsertParagraphRequest>()).Paragraph;

        Assert.Equal("image/png", Assert.Single(paragraph.Runs, run => run.InlineImage != null).InlineImage!.ContentType);
    }

    /// <summary>Cells are written from the last to the first, and each new note is matched to its text by position.</summary>
    [Fact]
    public void TableContentBatch_ListsTheNotesInTheOrderTheyAreCreated() {
        using WordDocument document = WordDocument.Create();
        WordTable table = document.AddTable(1, 2);
        table.Rows[0].Cells[0].Paragraphs[0].AddText("Left").AddFootnote("Left note");
        table.Rows[0].Cells[1].Paragraphs[0].AddText("Right").AddFootnote("Right note");
        var state = System.Text.Json.JsonSerializer.Deserialize<GoogleDocsApiDocumentResponse>("""
            {"body":{"content":[{"startIndex":1,"endIndex":30,"table":{"tableRows":[{"tableCells":[
              {"content":[{"startIndex":11,"endIndex":12,"paragraph":{}}]},
              {"content":[{"startIndex":13,"endIndex":14,"paragraph":{}}]}]}]}}]}}
            """)!;

        var prepared = GoogleDocsApiPayloadBuilder.BuildPreparedTableContentBatchUpdate(document.BuildGoogleDocsBatch(), state);

        int[] created = prepared.Payload.Requests.Where(request => request.CreateFootnote != null).Select(request => request.CreateFootnote!.Location.Index).ToArray();
        Assert.True(created[0] > created[1]);
        Assert.Equal(new[] { "Right note", "Left note" }, prepared.Footnotes.Select(note =>
            string.Concat(note.Paragraphs.SelectMany(paragraph => paragraph.Runs).Select(run => run.Text)).Trim()));
    }
}
