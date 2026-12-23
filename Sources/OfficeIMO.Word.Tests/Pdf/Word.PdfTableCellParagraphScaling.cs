using System.Diagnostics;
using System.IO.Compression;
using System.Reflection;
using System.Text.RegularExpressions;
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

    [Fact]
    public void SaveAsPdf_TableCellAlignmentReadsTextAfterABlankHyperlink() {
        // The visible text is in the run after the blank hyperlink.
        OfficeAlignment alignment = GetLeadingHyperlinkCellAlignment(
            _ => {
                _.AddHyperlink(" ", new Uri("https://example.com/"));
                _.AddText("Linked");
            },
            _ => _);

        Assert.Equal(OfficeAlignment.Center, alignment);
    }

    [Fact]
    public void SaveAsPdf_TableCellAlignmentReadsTheDropDownTextInAHyperlink() {
        // The only visible text is the cached text of a drop-down list in the hyperlink, which the cell's runs leave out.
        OfficeAlignment alignment = GetLeadingHyperlinkCellAlignment(
            _ => {
                _.AddHyperlink("Choice", new Uri("https://example.com/"));
                _.AddText(" ");
            },
            _ => Regex.Replace(_, "(<w:hyperlink [^>]*>)(.*?)(</w:hyperlink>)",
                "$1<w:sdt><w:sdtPr><w:dropDownList><w:listItem w:displayText=\"Choice\" w:value=\"Choice\"/></w:dropDownList></w:sdtPr>" +
                "<w:sdtContent>$2</w:sdtContent></w:sdt>$3"));

        Assert.Equal(OfficeAlignment.Center, alignment);
    }

    /// <summary>
    /// The alignment of a centered cell whose paragraph starts with a hyperlink. A paragraph Word saves starts with the
    /// hyperlink, without the empty run a new cell paragraph has, so the hyperlink's view stands for the paragraph.
    /// </summary>
    private static OfficeAlignment GetLeadingHyperlinkCellAlignment(Action<WordParagraph> build, Func<string, string> rewrite) {
        using WordDocument source = WordDocument.Create();
        WordParagraph paragraph = source.AddTable(1, 1).Rows[0].Cells[0].Paragraphs[0];
        paragraph.Alignment = OfficeAlignment.Center;
        build(paragraph);

        byte[] bytes = RewriteTableCellDocumentXml(source.ToBytes(), _ => rewrite(_.Replace("<w:r/><w:hyperlink", "<w:hyperlink")));
        using WordDocument loaded = WordDocument.Load(new MemoryStream(bytes));
        WordTableCell cell = loaded.Tables[0].Rows[0].Cells[0];
        Assert.True(cell.Paragraphs[0].IsHyperlink);

        MethodInfo method = typeof(WordPdfConverterExtensions).GetMethod("GetNativeCellHorizontalAlignment",
            BindingFlags.NonPublic | BindingFlags.Static, binder: null, new[] { typeof(WordTableCell) }, modifiers: null)!;
        return (OfficeAlignment)method.Invoke(null, new object[] { cell })!;
    }

    private static byte[] RewriteTableCellDocumentXml(byte[] source, Func<string, string> rewrite) {
        var output = new MemoryStream();
        output.Write(source, 0, source.Length);
        using (var archive = new ZipArchive(output, ZipArchiveMode.Update, leaveOpen: true)) {
            ZipArchiveEntry entry = archive.GetEntry("word/document.xml")!;
            string xml;
            using (var reader = new StreamReader(entry.Open())) xml = reader.ReadToEnd();
            string rewritten = rewrite(xml);
            Assert.NotEqual(xml, rewritten);
            entry.Delete();
            using var writer = new StreamWriter(archive.CreateEntry("word/document.xml").Open());
            writer.Write(rewritten);
        }
        return output.ToArray();
    }
}
