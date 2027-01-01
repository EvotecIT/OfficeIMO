using OfficeIMO.Pdf;
using PdfPigDocument = UglyToad.PdfPig.PdfDocument;
using Xunit;

namespace OfficeIMO.Tests.Pdf;

public partial class PdfPageFootnoteTests {
    [Fact]
    public void NotesOfAPageWithColumnsFillTheColumnsBelowOneSeparator() {
        PdfDocument document = PdfDocument.Create(Options());
        PdfFootnoteDefinition[] notes = Enumerable.Range(1, 2).Select(number => document.Content.DefineFootnote(body => {
            for (int line = 1; line <= 2; line++) body.Paragraph($"Note{number}Line{line}", style: Style());
        }, new PdfFootnoteOptions { Separator = body => body.Paragraph("Separator", style: Style()) })).ToArray();
        document.Content.Columns(column => {
            for (int line = 1; line <= 10; line++) {
                int current = line;
                column.Paragraph(paragraph => paragraph.AddRuns(new[] {
                    current is 2 or 7 ? PdfTextRun.Create("Body" + current).WithFootnoteReference(notes[current / 7]) : PdfTextRun.Create("Body" + current)
                }), style: Style());
            }
        }, new PdfMultiColumnOptions { ColumnCount = 2, BalanceLastPage = false });

        using PdfPigDocument pdf = PdfPigDocument.Open(document.ToBytes());
        UglyToad.PdfPig.Content.Word[] words = pdf.GetPage(1).GetWords().ToArray();
        UglyToad.PdfPig.Content.Word separator = Assert.Single(words, word => word.Text == "Separator");
        UglyToad.PdfPig.Content.Word[] noteWords = words.Where(word => word.Text.StartsWith("Note", StringComparison.Ordinal)).ToArray();
        Assert.Equal(4, noteWords.Length);
        Assert.Equal(2, noteWords.Count(word => word.BoundingBox.Left < 130D));
        Assert.All(noteWords, word => Assert.True(word.BoundingBox.Top < separator.BoundingBox.Bottom + 1D));
        Assert.All(words.Where(word => word.Text.StartsWith("Body", StringComparison.Ordinal)),
            word => Assert.True(word.BoundingBox.Bottom > separator.BoundingBox.Top - 1D));
        Assert.Equal(10, pdf.GetPages().SelectMany(page => page.GetWords()).Count(word => word.Text.StartsWith("Body", StringComparison.Ordinal)));
    }

    [Fact]
    public void NoteThatContinuesBelowColumnsWrapsToTheirWidth() {
        PdfDocument document = PdfDocument.Create(Options());
        string text = string.Join(" ", Enumerable.Range(1, 120).Select(index => "w" + index.ToString("000", System.Globalization.CultureInfo.InvariantCulture)));
        PdfFootnoteDefinition note = document.Content.DefineFootnote(body => body.Paragraph(text, style: Style()));
        document.Content.Paragraph(paragraph => paragraph.AddRuns(new[] { PdfTextRun.Create("Reference").WithFootnoteReference(note) }), style: Style());
        document.Content.Columns(column => {
            for (int line = 1; line <= 40; line++) column.Paragraph("Body" + line, style: Style());
        }, new PdfMultiColumnOptions { ColumnCount = 2, BalanceLastPage = false });

        using PdfPigDocument pdf = PdfPigDocument.Open(document.ToBytes());
        Assert.Equal(text.Split(' '), pdf.GetPages().SelectMany(page => page.GetWords()).Select(word => word.Text)
            .Where(word => word.Length == 4 && word[0] == 'w').OrderBy(word => word, StringComparer.Ordinal));
        UglyToad.PdfPig.Content.Word[] continued = pdf.GetPage(2).GetWords().Where(word => word.Text[0] == 'w').ToArray();
        Assert.NotEmpty(continued);
        Assert.DoesNotContain(continued, word => word.BoundingBox.Left < 130D && word.BoundingBox.Right > 130D);
    }

    [Theory]
    [InlineData("repeated")]
    [InlineData("rotated")]
    [InlineData("floating")]
    public void TableReferencesPrintTheirNoteOnceOnTheirFirstPage(string place) {
        PdfDocument document = PdfDocument.Create(Options());
        PdfFootnoteDefinition note = document.Content.DefineFootnote(body => body.Paragraph("TableNote", style: Style()));
        PdfTableStyle style = FootnoteTableStyle();
        if (place == "repeated") style.HeaderRowCount = 1;
        if (place == "floating") style.Position = new PdfTablePosition();
        var reference = new PdfTableCell(new[] { PdfTextRun.Create("Mark").WithFootnoteReference(note) }, paragraphs: null,
            textRotation: place == "rotated" ? 90 : 0);
        var rows = new List<PdfTableCell[]> { new[] { reference, new PdfTableCell("First") } };
        if (place == "repeated")
            for (int row = 1; row <= 14; row++) rows.Add(new[] { new PdfTableCell("Row" + row), new PdfTableCell("Text") });
        document.Content.Table(rows, new PdfTableOptions { Style = style });
        document.Content.Paragraph("After", style: Style());

        using PdfPigDocument pdf = PdfPigDocument.Open(document.ToBytes());
        Assert.Equal(1, pdf.GetPages().Sum(page => page.Text.Split(new[] { "TableNote" }, StringSplitOptions.None).Length - 1));
        Assert.Contains("TableNote", pdf.GetPage(1).Text);
        if (place == "repeated") Assert.Contains("Mark", pdf.GetPage(2).Text);
    }
}
