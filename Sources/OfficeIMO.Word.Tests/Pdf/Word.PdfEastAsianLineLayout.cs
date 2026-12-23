using OfficeIMO.Pdf;
using OfficeIMO.TestAssets;
using OfficeIMO.Word;
using OfficeIMO.Word.Pdf;
using PdfPigDocument = UglyToad.PdfPig.PdfDocument;
using W = DocumentFormat.OpenXml.Wordprocessing;
using Xunit;

namespace OfficeIMO.Tests;

public sealed class WordPdfEastAsianLineLayoutTests {
    private const string Family = "OfficeIMO Asian";

    [Theory]
    [InlineData(true, null, 5D, 5D)]
    [InlineData(true, false, 5D, 0D)]
    [InlineData(false, null, 0D, 0D)]
    public void SpaceSeparatesIdeographsFromLatinTextInEastAsianLayout(bool eastAsian, bool? digitSpacing, double letterGap, double digitGap) {
        double[] starts = Letters("\u6F22A\u6F221", eastAsian, digitSpacing).Select(letter => letter.StartBaseLine.X).ToArray();
        Assert.Equal(4, starts.Length);
        double advance = Letters("\u6F22\u6F22", eastAsian, null).Select(letter => letter.StartBaseLine.X).Aggregate((first, second) => second - first);
        Assert.Equal(letterGap, starts[1] - starts[0] - advance, 1);
        Assert.Equal(letterGap, starts[2] - starts[1] - advance, 1);
        Assert.Equal(digitGap, starts[3] - starts[2] - advance, 1);
    }

    // Without East Asian layout an unspaced stretch of ideographs is one word, so it starts on the next line.
    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public void LinesBreakBetweenIdeographsOnlyInEastAsianLayout(bool eastAsian) {
        string text = new string('A', 15) + " " + new string('\u6F22', 20);
        var letters = Letters(text, eastAsian, null);
        double firstLine = letters.Max(letter => letter.StartBaseLine.Y);
        Assert.Equal(eastAsian, letters.Any(letter => letter.Value == "\u6F22" && letter.StartBaseLine.Y > firstLine - 1D));
        Assert.Equal(20, letters.Count(letter => letter.Value == "\u6F22"));
    }

    private static IReadOnlyList<UglyToad.PdfPig.Content.Letter> Letters(string text, bool eastAsian, bool? digitSpacing) {
        using WordDocument document = WordDocument.Create();
        WordPartXml.EditSettings(document, settings => {
            settings.RemoveAllChildren<W.ThemeFontLanguages>();
            settings.RemoveAllChildren<W.Compatibility>();
            if (eastAsian) settings.AddChild(new W.Compatibility(new W.UseFarEastLayout()));
        });
        WordParagraph paragraph = document.AddParagraph(text);
        paragraph.EditRun(run => run.RunProperties = new W.RunProperties(
            new W.RunFonts { Ascii = Family, HighAnsi = Family, EastAsia = Family }, new W.FontSize { Val = "40" }));
        if (digitSpacing is { } digits) paragraph.Edit(p => (p.ParagraphProperties ??= new W.ParagraphProperties())
            .AddChild(new W.AutoSpaceDN { Val = digits }));
        var options = new PdfCreateOptions { ResourcePolicy = PdfResourcePolicy.CreatePortableDeterministic() };
        options.RegisterNamedFontFamily(new PdfEmbeddedFontFamily(Family,
            ManagedTextShapingTestAssets.CreateFontWithUniformAdvance(1000, 1000, ' ', '1', 'A', 0x6F22)));
        using var pdf = PdfPigDocument.Open(document.ToPdf(new WordPdfExportOptions { IncludePageNumbers = false, PdfOptions = options })
            .ToBytes(new PdfSaveOptions { LossPolicy = OfficeIMO.OfficeLossPolicy.Report }));
        return pdf.GetPage(1).Letters.Where(letter => letter.Value != " ").ToArray();
    }
}
