using OfficeIMO.Word;
using OfficeIMO.Word.Pdf;
using OfficeIMO.Pdf;
using PdfPigDocument = UglyToad.PdfPig.PdfDocument;
using Xunit;

namespace OfficeIMO.Tests;

public partial class Word {
    [Fact]
    public void SaveAsPdf_KeepsAWordWithASlashWholeAtTheLineEnd() {
        // The line has room for "content/" but Word breaks inside a word only after a hyphen or a dash.
        var words = ReadCompoundWordLine("content/specific");
        Assert.Contains(words, word => word.Text == "content/specific");
    }

    [Fact]
    public void SaveAsPdf_WrapsACompoundWordAfterItsHyphen() {
        // The line has room for "content-" but not for the whole compound, so Word breaks after the hyphen.
        var words = ReadCompoundWordLine("content-specific");
        var head = Assert.Single(words, word => word.Text == "content-");
        var tail = Assert.Single(words, word => word.Text == "specific");
        Assert.True(head.BoundingBox.Bottom > tail.BoundingBox.Top, "The rest of the compound starts the next line.");
    }

    [Fact]
    public void SaveAsPdf_WrapsANumberAfterItsHyphen() {
        // Word breaks after a hyphen between digits too, where the Unicode rules keep the number together.
        var words = ReadCompoundWordLine("0596-81234455667");
        var head = Assert.Single(words, word => word.Text == "0596-");
        var tail = Assert.Single(words, word => word.Text == "81234455667");
        Assert.True(head.BoundingBox.Bottom > tail.BoundingBox.Top, "The rest of the number starts the next line.");
    }

    private static List<UglyToad.PdfPig.Content.Word> ReadCompoundWordLine(string compound) {
        // Courier advances 7.2 pt at 12 pt, so a Letter or A4 line holds 62 to 65 characters: the 53-character
        // prefix leaves room for the first 8 characters of the compound but not for all 16.
        using WordDocument document = WordDocument.Create();
        WordParagraph paragraph = document.AddParagraph(string.Concat(Enumerable.Repeat("abcde ", 8)) + "wxyz " + compound + " tail");
        paragraph.FontFamily = "Courier New";
        paragraph.FontSize = global::OfficeIMO.OfficeLength.Points(12);
        using var pdf = PdfPigDocument.Open(document.ToPdf(new WordPdfExportOptions {
            IncludePageNumbers = false,
            PdfOptions = { ResourcePolicy = PdfResourcePolicy.CreatePortableDeterministic() }
        }).ToBytes());
        return pdf.GetPage(1).GetWords().ToList();
    }

    [Theory]
    [InlineData(false, "none", 3)]
    [InlineData(true, "none", 3)]
    [InlineData(false, "unconfigured", 3)]
    [InlineData(true, "unconfigured", 3)]
    [InlineData(false, "collapse", 1)]
    [InlineData(true, "collapse", 1)]
    [InlineData(false, "preformatted", 3)]
    [InlineData(true, "preformatted", 3)]
    public void SaveAsPdf_PreservesWordSpacesByDefaultAndHonorsExplicitPdfPolicy(bool table, string policy, int separatorCount) {
        using WordDocument word = WordDocument.Create();
        WordParagraph paragraph;
        if (table) paragraph = word.AddTable(1, 1, WordTableStyle.TableGrid).Rows[0].Cells[0].Paragraphs[0];
        else paragraph = word.AddParagraph();
        paragraph.Text = "  ALPHA   BETA"; paragraph.FontSize = global::OfficeIMO.OfficeLength.Points(12); paragraph.FontFamily = "Arial";
        PdfCreateOptions? pdfOptions = policy == "none" ? null : new PdfCreateOptions { DefaultFontSize = global::OfficeIMO.OfficeLength.Points(12D) };
        if (policy == "collapse") pdfOptions!.TextWhitespaceMode = PdfTextWhitespaceMode.Collapse;
        if (policy == "preformatted") pdfOptions!.TextWhitespaceMode = PdfTextWhitespaceMode.Preformatted;
        PdfTextWhitespaceMode? callerValue = pdfOptions?.TextWhitespaceMode;
        string source = WordPartXml.Document(word).OuterXml;
        using var pdf = PdfPigDocument.Open(word.ToPdf(new WordPdfExportOptions {
            IncludePageNumbers = false,
            PdfOptions = (pdfOptions).With(configured => { configured.FontFamily = "Arial"; configured.ResourcePolicy = PdfResourcePolicy.CreatePortableDeterministic(); })
        }).ToBytes());
        var letters = pdf.GetPage(1).Letters.Where(l => !string.IsNullOrWhiteSpace(l.Value)).ToArray();
        Assert.Equal("ALPHABETA", string.Concat(letters.Select(l => l.Value)));
        Assert.InRange(Math.Abs(letters[5].StartBaseLine.X - letters[0].StartBaseLine.X - 39.348D - separatorCount * 3.336D), 0, .02D);
        Assert.Equal(callerValue, pdfOptions?.TextWhitespaceMode);
        Assert.Equal(source, WordPartXml.Document(word).OuterXml);
    }

    [Fact]
    public void SaveAsPdf_DefaultSpaceFlowWrapsOnceAndCloneRetainsExplicitOverride() {
        using WordDocument word = WordDocument.Create();
        WordParagraph paragraph = word.AddParagraph("ALPHA" + new string(' ', 60) + "BETA");
        paragraph.FontSize = global::OfficeIMO.OfficeLength.Points(12); paragraph.FontFamily = "Arial";
        PdfCreateOptions unconfigured = new PdfCreateOptions { DefaultFontSize = global::OfficeIMO.OfficeLength.Points(12D) }.Clone();
        var options = new WordPdfExportOptions {
            IncludePageNumbers = false,
            PdfOptions = (unconfigured).With(configured => { configured.FontFamily = "Arial"; configured.ResourcePolicy = PdfResourcePolicy.CreatePortableDeterministic(); }),
            PageSize = new OfficePageSize(OfficeIMO.OfficeLength.Points(240D),OfficeIMO.OfficeLength.Points(792D)),
            Margins = OfficeInsets.Uniform(OfficeIMO.OfficeLength.Points(72D))
        };
        using var normal = PdfPigDocument.Open(word.ToPdf(options).ToBytes());
        var letters = normal.GetPage(1).Letters.Where(l => !string.IsNullOrWhiteSpace(l.Value)).ToArray();
        Assert.InRange(letters[0].StartBaseLine.Y - letters[5].StartBaseLine.Y, 12D, 16D);
        Assert.InRange(Math.Abs(letters[5].StartBaseLine.X - 72D), 0, .02D);
        PdfCreateOptions explicitOptions = new PdfCreateOptions { DefaultFontSize = global::OfficeIMO.OfficeLength.Points(12D), TextWhitespaceMode = PdfTextWhitespaceMode.Collapse }.Clone();
        options.PdfOptions = (explicitOptions).KeepingResourcesOf(options.PdfOptions);
        using var collapsed = PdfPigDocument.Open(word.ToPdf(options).ToBytes());
        var collapsedLetters = collapsed.GetPage(1).Letters.Where(l => !string.IsNullOrWhiteSpace(l.Value)).ToArray();
        Assert.Equal(collapsedLetters[0].StartBaseLine.Y, collapsedLetters[5].StartBaseLine.Y, 3);
        Assert.Equal(PdfTextWhitespaceMode.Collapse, explicitOptions.TextWhitespaceMode);
    }
}
