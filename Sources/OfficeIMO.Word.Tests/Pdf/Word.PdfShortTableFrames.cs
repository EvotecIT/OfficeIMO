using OfficeIMO.Word;
using OfficeIMO.Word.Pdf;
using Xunit;
using PdfPigDocument = UglyToad.PdfPig.PdfDocument;

namespace OfficeIMO.Tests;

/// <summary>Pages that are too short for the paragraph rules of a table cell, with the lines Word puts on each of them.</summary>
public sealed class WordPdfShortTableFrameTests {
    [Theory]
    [InlineData(WordCompatibilityMode.Word2013, 2, "H|B1 B2|B3 B4|H B5")]
    [InlineData(WordCompatibilityMode.Word2013, 3, "H B1 B2|B3 B4 B5")]
    [InlineData(WordCompatibilityMode.Word2013, 4, "H B1 B2 B3|H B4 B5")]
    [InlineData(WordCompatibilityMode.Word2010, 2, "H B1|H B2|H B3|H B4|H B5")]
    public void ARepeatedHeaderIsLeftOutWhereTheTextBelowItCouldNotBreakWell(WordCompatibilityMode mode, int room, string expected) {
        using WordDocument document = WordDocument.Create();
        document.CompatibilitySettings.CompatibilityMode = mode;
        WordTable table = document.AddTable(2, 1, WordTableStyle.TableGrid);
        table.RepeatHeaderRow = true;
        Format(table.Rows[0].Cells[0].Paragraphs[0], "H");
        Format(table.Rows[1].Cells[0].Paragraphs[0], "B1\nB2\nB3\nB4\nB5");

        Assert.Equal(expected, Pages(document, room));
    }

    [Fact]
    public void ATableWithANestedTableLeavesTheRepeatedHeaderOutToo() {
        using WordDocument document = WordDocument.Create();
        WordTable table = document.AddTable(3, 1, WordTableStyle.TableGrid);
        table.RepeatHeaderRow = true;
        Format(table.Rows[0].Cells[0].Paragraphs[0], "H");
        Format(table.Rows[1].Cells[0].Paragraphs[0], "B1\nB2\nB3\nB4\nB5");
        WordTable nested = table.Rows[2].Cells[0].AddTable(1, 1, WordTableStyle.TableGrid);
        Format(nested.Rows[0].Cells[0].Paragraphs[0], "N");

        string pages = Pages(document, 2);
        Assert.StartsWith("H|B1 B2|B3 B4|H B5", pages, StringComparison.Ordinal);
        Assert.Contains("N", pages);
    }

    [Theory]
    [InlineData(2, "A|B1 B2|B3")]
    [InlineData(3, "A|B1 B2 B3")]
    [InlineData(4, "A B1 B2 B3")]
    public void ACellParagraphLeavesTheNextOneBeforeItLeavesASingleLine(int room, string expected) {
        using WordDocument document = WordDocument.Create();
        WordTable table = document.AddTable(1, 1, WordTableStyle.TableGrid);
        WordTableCell cell = table.Rows[0].Cells[0];
        Format(cell.Paragraphs[0], "A");
        cell.Paragraphs[0].KeepWithNext = true;
        Format(cell.AddParagraph(), "B1\nB2\nB3");

        Assert.Equal(expected, Pages(document, room));
    }

    private static void Format(WordParagraph paragraph, string text) {
        paragraph.Text = text;
        paragraph.LineSpacing = OfficeLineSpacing.Exact(OfficeLength.Points(12D));
        paragraph.SpacingBefore = paragraph.SpacingAfter = OfficeLength.Zero;
        paragraph.AvoidWidowAndOrphan = true;
    }

    /// <summary>The words of the table on each page that has room for a number of lines.</summary>
    private static string Pages(WordDocument document, int room) {
        byte[] bytes = document.ToPdf(new WordPdfExportOptions {
            IncludePageNumbers = false, Margins = OfficeInsets.Uniform(OfficeLength.Points(36D)),
            PageSize = new OfficePageSize(OfficeLength.Points(400D), OfficeLength.Points(75D + 12D * room))
        }).ToBytes();
        using PdfPigDocument pdf = PdfPigDocument.Open(bytes);
        return string.Join("|", pdf.GetPages().Select(page => string.Join(" ", page.GetWords()
            .OrderByDescending(word => word.BoundingBox.Bottom).Select(word => word.Text))));
    }
}
