using OfficeIMO.Word;
using OfficeIMO.Word.Pdf;
using Xunit;
using PdfPigDocument = UglyToad.PdfPig.PdfDocument;

namespace OfficeIMO.Tests;

public partial class Word {
    [Theory]
    [InlineData("together")]
    [InlineData("next")]
    [InlineData("widow")]
    public void SaveAsPdf_MergedCellKeepsItsSourceParagraphPagination(string rule) {
        using WordDocument document = WordDocument.Create();
        WordTable table = document.AddTable(3, 2);
        table.ConditionalFormattingFirstRow = false;
        int firstCount = rule == "next" ? 3 : 4;
        WordTableCell anchor = table.Rows[0].Cells[0];
        WordParagraph first = anchor.Paragraphs[0];
        first.Text = "First1";
        for (int n = 2; n <= firstCount; n++) { first.AddBreak(); first.AddText($"First{n}"); }
        WordParagraph second = anchor.AddParagraph("Second1");
        for (int n = 2; n <= 8 - firstCount; n++) { second.AddBreak(); second.AddText($"Second{n}"); }
        for (int row = 0; row < 3; row++) {
            table.Rows[row].Cells[1].Paragraphs[0].Text = $"Neighbour{row}";
            foreach (WordTableCell cell in table.Rows[row].Cells) {
                cell.MarginTop = cell.MarginBottom = global::OfficeIMO.OfficeLength.Zero;
                foreach (WordParagraph paragraph in cell.Paragraphs) {
                    paragraph.FontFamily = "Arial"; paragraph.FontSize = global::OfficeIMO.OfficeLength.Points(12);
                    paragraph.LineSpacingBefore = paragraph.LineSpacingAfter = global::OfficeIMO.OfficeLength.Zero;
                    paragraph.LineSpacing = global::OfficeIMO.Word.WordLineSpacing.Exact(global::OfficeIMO.OfficeLength.Emus(checked((long)(400) * 635)));
                    paragraph.KeepLinesTogetherOverride = false; paragraph.KeepWithNextOverride = false;
                    paragraph.AvoidWidowAndOrphanOverride = false;
                }
            }
        }
        first.KeepLinesTogetherOverride = rule == "together";
        first.KeepWithNextOverride = rule == "next";
        first.AvoidWidowAndOrphanOverride = rule == "widow";
        table.MergeCells(0, 0, 3, 1, copyParagraphs: true);
        Assert.Empty(document.ValidateDocument());
        using PdfPigDocument pdf = PdfPigDocument.Open(document.ToPdf(new WordPdfExportOptions {
            IncludePageNumbers = false, PageSize = new global::OfficeIMO.OfficePageSize(OfficeIMO.OfficeLength.Points(300),OfficeIMO.OfficeLength.Points(140)),
            Margins = global::OfficeIMO.OfficeInsets.Uniform(OfficeIMO.OfficeLength.Points(20))
        }).ToBytes(new OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeIMO.OfficeLossPolicy.Report }));
        var words = pdf.GetPages().SelectMany(page => page.GetWords().Select(word => (page.Number, word.Text))).ToArray();
        int PageOf(string marker) => Assert.Single(words, word => word.Text == marker).Number;
        if (rule == "next") Assert.Equal(PageOf("First3"), PageOf("Second1"));
        else if (rule == "together") Assert.Equal(PageOf("First1"), PageOf("First4"));
        else Assert.All(Enumerable.Range(1, firstCount).Select(n => PageOf($"First{n}")).GroupBy(page => page), group => Assert.True(group.Count() >= 2));
    }

    [Theory]
    [InlineData(2)]
    [InlineData(4)]
    [InlineData(6)]
    public void SaveAsPdf_VerticallyMergedCellTextContinuesWithinPageMargins(int paragraphsPerRow) {
        using WordDocument document = WordDocument.Create();
        WordTable table = document.AddTable(3, 2);
        table.ConditionalFormattingFirstRow = false;
        table.StyleDetails!.BordersForAllSides(WordBorderStyle.Single, global::OfficeIMO.OfficeLength.Points(0.5), OfficeIMO.OfficeColor.Black);
        for (int row = 0; row < 3; row++) {
            for (int column = 0; column < 2; column++) {
                WordTableCell cell = table.Rows[row].Cells[column];
                cell.MarginTop = cell.MarginBottom = global::OfficeIMO.OfficeLength.Zero;
                cell.Paragraphs[0].Text = column == 0 ? $"SpanToken{row * paragraphsPerRow + 1}" : $"Neighbour{row}";
                if (column == 0)
                    for (int paragraph = 1; paragraph < paragraphsPerRow; paragraph++)
                        cell.AddParagraph($"SpanToken{row * paragraphsPerRow + paragraph + 1}");
                foreach (WordParagraph paragraph in cell.Paragraphs) {
                    paragraph.FontFamily = "Arial";
                    paragraph.FontSize = global::OfficeIMO.OfficeLength.Points(12);
                    paragraph.LineSpacingBefore = paragraph.LineSpacingAfter = global::OfficeIMO.OfficeLength.Zero;
                    paragraph.LineSpacing = global::OfficeIMO.Word.WordLineSpacing.Multiple((240) / 240D);
                }
            }
        }
        table.MergeCells(0, 0, 3, 1, copyParagraphs: true);
        Assert.Empty(document.ValidateDocument());
        using PdfPigDocument pdf = PdfPigDocument.Open(document.ToPdf(new WordPdfExportOptions {
            IncludePageNumbers = false, PageSize = new global::OfficeIMO.OfficePageSize(OfficeIMO.OfficeLength.Points(300),OfficeIMO.OfficeLength.Points(120)),
            Margins = global::OfficeIMO.OfficeInsets.Uniform(OfficeIMO.OfficeLength.Points(20))
        }).ToBytes(new OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeIMO.OfficeLossPolicy.Report }));
        Assert.True(pdf.NumberOfPages > 1);
        var words = pdf.GetPages().SelectMany(page => page.GetWords().Select(word => (page.Number, Word: word))).ToArray();
        for (int token = 1; token <= paragraphsPerRow * 3; token++) {
            Assert.True(words.Count(item => item.Word.Text == $"SpanToken{token}") == 1,
                $"SpanToken{token} must appear once: " + string.Join("; ", words.Select(item => $"{item.Word.Text}@{item.Number}:{item.Word.BoundingBox.Bottom:F2}")));
            var occurrence = Assert.Single(words, item => item.Word.Text == $"SpanToken{token}");
            // Glyph descent can extend slightly outside the nominal text line box.
            Assert.True(occurrence.Word.BoundingBox.Bottom >= 19D,
                $"SpanToken{token} extends below the body on page {occurrence.Number}: {occurrence.Word.BoundingBox.Bottom}.");
        }
        for (int row = 0; row < 3; row++)
            Assert.Single(words, item => item.Word.Text == $"Neighbour{row}");
        Assert.True(Assert.Single(words, item => item.Word.Text == $"SpanToken{paragraphsPerRow * 3}").Number > 1);
    }
}
