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

    // An ideograph outside the first plane takes two characters in the text but is one letter.
    [Fact]
    public void SpaceSeparatesSupplementaryIdeographsFromLatinText() {
        const string ideograph = "\U00020000";
        double[] together = Letters(ideograph + ideograph, true, null).Select(letter => letter.StartBaseLine.X).ToArray();
        double[] mixed = Letters(ideograph + "A" + ideograph, true, null).Select(letter => letter.StartBaseLine.X).ToArray();
        Assert.Equal(2, together.Length);
        Assert.Equal(3, mixed.Length);
        Assert.Equal(5D, mixed[1] - mixed[0] - (together[1] - together[0]), 1);
        Assert.Equal(5D, mixed[2] - mixed[1] - (together[1] - together[0]), 1);
    }

    [Fact]
    public void AnEmptyRunBetweenIdeographAndLatinTextKeepsTheirSpace() {
        double[] joined = Letters("\u6F22A", true, null).Select(letter => letter.StartBaseLine.X).ToArray();
        double[] split = Letters("\u6F22", true, null, afterEmptyRun: "A").Select(letter => letter.StartBaseLine.X).ToArray();
        Assert.Equal(2, split.Length);
        Assert.Equal(joined[1] - joined[0], split[1] - split[0], 1);
    }

    // The run is condensed by 2 points; balancing counts the ideograph as two characters and the letter as one.
    [Theory]
    [InlineData(true, 16D)]
    [InlineData(false, 18D)]
    public void BalancedIdeographsTakeCharacterSpacingTwice(bool balanced, double ideographAdvance) {
        double[] starts = Letters("\u6F22\u6F22", true, null, condensed: true, balanced).Select(letter => letter.StartBaseLine.X).ToArray();
        Assert.Equal(ideographAdvance, starts[1] - starts[0], 1);
        starts = Letters("AAA", true, null, condensed: true, balanced).Select(letter => letter.StartBaseLine.X).ToArray();
        Assert.Equal(18D, starts[1] - starts[0], 1);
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

    // A line of 22 characters: the Latin word does not fit after the ideographs and moves to the next line whole.
    [Fact]
    public void LatinWordAfterIdeographsStaysWholeAtTheLineEnd() {
        var letters = Letters(new string('\u6F22', 20) + "AAAA" + new string('\u6F22', 3), true, null);
        Assert.Equal(27, letters.Count);
        Assert.Single(letters.Where(letter => letter.Value == "A").Select(letter => Math.Round(letter.StartBaseLine.Y)).Distinct());
    }

    private static IReadOnlyList<UglyToad.PdfPig.Content.Letter> Letters(string text, bool eastAsian, bool? digitSpacing,
        bool condensed = false, bool balanced = false, string? afterEmptyRun = null) {
        using WordDocument document = WordDocument.Create();
        WordPartXml.EditSettings(document, settings => {
            settings.RemoveAllChildren<W.ThemeFontLanguages>();
            settings.RemoveAllChildren<W.Compatibility>();
            if (eastAsian) settings.AddChild(balanced
                ? new W.Compatibility(new W.BalanceSingleByteDoubleByteWidth(), new W.UseFarEastLayout())
                : new W.Compatibility(new W.UseFarEastLayout()));
        });
        WordParagraph paragraph = document.AddParagraph(text);
        paragraph.EditRun(run => run.RunProperties = new W.RunProperties(
            new W.RunFonts { Ascii = Family, HighAnsi = Family, EastAsia = Family }, new W.FontSize { Val = "40" }));
        if (condensed) paragraph.EditRun(run => run.RunProperties!.InsertBefore(new W.Spacing { Val = -40 }, run.RunProperties.GetFirstChild<W.FontSize>()));
        if (digitSpacing is { } digits) paragraph.Edit(p => (p.ParagraphProperties ??= new W.ParagraphProperties())
            .AddChild(new W.AutoSpaceDN { Val = digits }));
        if (afterEmptyRun != null) paragraph.Edit(p => {
            W.Run first = p.GetFirstChild<W.Run>()!;
            W.Run Copy(string value) => new((W.RunProperties)first.RunProperties!.CloneNode(true), new W.Text(value));
            p.Append(Copy(string.Empty), Copy(afterEmptyRun));
        });
        var options = new PdfCreateOptions { ResourcePolicy = PdfResourcePolicy.CreatePortableDeterministic() };
        options.RegisterNamedFontFamily(new PdfEmbeddedFontFamily(Family,
            ManagedTextShapingTestAssets.CreateFontWithUniformAdvance(1000, 1000, ' ', '1', 'A', 0x6F22, 0x20000)));
        using var pdf = PdfPigDocument.Open(document.ToPdf(new WordPdfExportOptions { IncludePageNumbers = false, PdfOptions = options })
            .ToBytes(new PdfSaveOptions { LossPolicy = OfficeIMO.OfficeLossPolicy.Report }));
        return pdf.GetPage(1).Letters.Where(letter => letter.Value != " ").ToArray();
    }
}
