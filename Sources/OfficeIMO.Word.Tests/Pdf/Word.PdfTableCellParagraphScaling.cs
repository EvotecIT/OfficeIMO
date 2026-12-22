using System.Diagnostics;
using OfficeIMO.Word;
using OfficeIMO.Word.Pdf;
using PdfPigDocument = UglyToad.PdfPig.PdfDocument;
using PdfPigWord = UglyToad.PdfPig.Content.Word;
using Xunit;

namespace OfficeIMO.Tests;

public partial class Word {
#if WORD_PERFORMANCE_EVIDENCE
    [Trait("Category", "Performance")]
    [Trait("Category", "WordPerformanceEvidence")]
#endif
    [Fact]
    public void SaveAsPdf_TableCellParagraphWithManyRunsConvertsInLinearTime() {
#if WORD_PERFORMANCE_EVIDENCE
        const int runCount = 3000;
#else
        const int runCount = 40;
#endif
        using WordDocument source = WordDocument.Create();
        WordTable table = source.AddTable(3, 1);
        // Each run is a separate view of the cell paragraph in WordTableCell.Paragraphs.
        WordParagraph centered = table.Rows[0].Cells[0].Paragraphs[0];
        centered.Alignment = OfficeAlignment.Center;
        var expected = new List<string>();
        for (int index = 0; index < runCount; index++) {
            string text = "word" + index;
            WordParagraph run = centered.AddText(text + " ");
            if (index % 2 == 1) run.Bold = true;
            expected.Add(text);
        }
        WordParagraph right = table.Rows[1].Cells[0].Paragraphs[0];
        right.Alignment = OfficeAlignment.Right;
        right.AddText("RIGHT ");
        right.AddText("MOST").Bold = true;
        WordParagraph middle = table.Rows[2].Cells[0].Paragraphs[0];
        middle.Alignment = OfficeAlignment.Center;
        middle.AddText("MID ");
        middle.AddText("DLE").Bold = true;

        using WordDocument loaded = WordDocument.Load(new MemoryStream(source.ToBytes()));
        var stopwatch = Stopwatch.StartNew();
        byte[] bytes = loaded.ToPdf(new WordPdfExportOptions { IncludePageNumbers = false }).ToBytes();
        stopwatch.Stop();

        using PdfPigDocument pdf = PdfPigDocument.Open(bytes);
        List<(int Page, PdfPigWord Word)> words = pdf.GetPages()
            .SelectMany(_ => _.GetWords().Select(word => (_.Number, word)))
            .ToList();
        List<(int Page, PdfPigWord Word)> runWords = words
            .Where(_ => _.Word.Text.StartsWith("word", StringComparison.Ordinal))
            .ToList();
        Assert.Equal(expected, runWords.Select(_ => _.Word.Text));

        // The long paragraph stays centered on every line, and the short cells keep their own alignment.
        var lines = runWords
            .GroupBy(_ => (_.Page, Math.Round(_.Word.BoundingBox.Bottom)))
            .Select(_ => (Left: _.Min(_ => _.Word.BoundingBox.Left), Right: _.Max(_ => _.Word.BoundingBox.Right)))
            .ToList();
        double center = (lines[0].Left + lines[0].Right) / 2D;
        Assert.All(lines, _ => Assert.InRange((_.Left + _.Right) / 2D, center - 3D, center + 3D));
        PdfPigWord rightStart = Assert.Single(words, _ => _.Word.Text == "RIGHT").Word;
        PdfPigWord rightEnd = Assert.Single(words, _ => _.Word.Text == "MOST").Word;
        Assert.True(rightStart.BoundingBox.Left > center, "The right-aligned cell should start right of the cell center.");
        Assert.True(rightEnd.BoundingBox.Right >= lines.Max(_ => _.Right) - .5D, "The right-aligned cell should end at the cell's right edge.");
        PdfPigWord middleStart = Assert.Single(words, _ => _.Word.Text == "MID").Word;
        PdfPigWord middleEnd = Assert.Single(words, _ => _.Word.Text == "DLE").Word;
        Assert.InRange((middleStart.BoundingBox.Left + middleEnd.BoundingBox.Right) / 2D, center - 3D, center + 3D);
#if WORD_PERFORMANCE_EVIDENCE
        Assert.True(stopwatch.Elapsed < TimeSpan.FromSeconds(10), $"Conversion took {stopwatch.Elapsed}.");
#endif
    }
}
