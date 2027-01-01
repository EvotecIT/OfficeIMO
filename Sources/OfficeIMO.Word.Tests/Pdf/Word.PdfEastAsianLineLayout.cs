using OfficeIMO.Pdf;
using OfficeIMO.TestAssets;
using OfficeIMO.Word;
using OfficeIMO.Word.Pdf;
using PdfPigDocument = UglyToad.PdfPig.PdfDocument;
using W = DocumentFormat.OpenXml.Wordprocessing;
using Xunit;

namespace OfficeIMO.Tests;

public sealed class WordPdfEastAsianLineLayoutTests {
    // Word asks whether the default font is an East Asian one, which a name in an East Asian script tells.
    private const string Family = "OfficeIMO \u6F22";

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

    // A page reference is brought up to date from one digit to two, and the space beside the ideograph after it follows its last digit.
    [Fact]
    public void SpaceFollowsTheLastDigitOfAPageReference() {
        double[] starts = Letters("\u6F22", true, null, pageReference: 11).Select(letter => letter.StartBaseLine.X).ToArray();
        Assert.Equal(new[] { 0D, 25D, 45D, 70D }, starts.Select(x => Math.Round(x - starts[0], 1)));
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

    // The run is condensed by 2 points; balancing counts the ideograph as two characters and the letter as one. A single Korean
    // letter counts as two as well, and a Hangul syllable as one.
    [Theory]
    [InlineData('\u6F22', true, 16D)]
    [InlineData('\u6F22', false, 18D)]
    [InlineData('\u3131', true, 16D)]
    [InlineData('\uAC00', true, 18D)]
    public void BalancedIdeographsTakeCharacterSpacingTwice(char ideograph, bool balanced, double ideographAdvance) {
        double[] starts = Letters(new string(ideograph, 2), true, null, condensed: true, balanced).Select(letter => letter.StartBaseLine.X).ToArray();
        Assert.Equal(ideographAdvance, starts[1] - starts[0], 1);
        starts = Letters("AAA", true, null, condensed: true, balanced).Select(letter => letter.StartBaseLine.X).ToArray();
        Assert.Equal(18D, starts[1] - starts[0], 1);
    }

    // Full-width marks count twice as well. In a grid of lines and characters every character takes the grid's spacing, here -2 points,
    // whatever its size; where the widths are balanced a letter takes half of it.
    [Theory]
    [InlineData("\u3002\u3002", true, 0, 16D)]
    [InlineData("\u6F22\u6F22", true, -8192, 14D)]
    [InlineData("AA", true, -8192, 17D)]
    [InlineData("\u6F22\u6F22", false, -8192, 16D)]
    [InlineData("AA", false, -8192, 16D)]
    public void BalancedMarksAndTheCharacterGridSpaceTheText(string text, bool balanced, int grid, double advance) {
        double[] starts = Letters(text, true, null, condensed: true, balanced, grid: grid).Select(letter => letter.StartBaseLine.X).ToArray();
        Assert.Equal(advance, starts[1] - starts[0], 1);
    }

    // Kerned text closes up two adjacent full-width marks: the first one gives up half of its width.
    [Theory]
    [InlineData("\u3002\u300C\u6F22", true, "zh-CN", 10D)]
    [InlineData("\u3002\u300C\u6F22", true, "ja-JP", 10D)]
    [InlineData("\u3002\u300C\u6F22", false, "zh-CN", 20D)]
    [InlineData("\u3002\u300C\u6F22", true, "ko-KR", 20D)]
    [InlineData("\u3002\u6F22\u6F22", true, "zh-CN", 20D)]
    public void KernedTextClosesUpAdjacentMarks(string text, bool kerned, string language, double advance) {
        double[] starts = Letters(text, true, null, language: language, kerned: kerned).Select(letter => letter.StartBaseLine.X).ToArray();
        Assert.Equal(advance, starts[1] - starts[0], 1);
        Assert.Equal(20D, starts[2] - starts[1], 1);
    }

    // Smaller text beside the line gives up half of the width it is drawn with, and takes a quarter of it where scripts meet.
    [Theory]
    [InlineData("\u6F22\u3002\u300C\u6F22", .5D)]
    [InlineData("\u6F22\u6F22A\u6F22", 1.25D)]
    public void RaisedTextClosesUpAndSpacesItsMarksByTheSizeItIsDrawnWith(string text, double share) {
        double[] starts = Letters(text, true, null, kerned: true, raised: true).Select(letter => letter.StartBaseLine.X).ToArray();
        double size = starts[1] - starts[0];
        Assert.InRange(size, 5D, 15D);
        Assert.Equal(share * size, starts[2] - starts[1], 1);
    }

    // A proportional font has no empty half beside its marks, so Word leaves them where they are.
    [Theory]
    [InlineData("\u300C\u300C\u6F22", 500)]
    [InlineData("\u3002\u300C\u6F22", 800)]
    public void KernedTextKeepsAdjacentMarksOfProportionalFonts(string text, int width) {
        byte[] font = ManagedTextShapingTestAssets.CreateFontWithLayoutMetrics(1000, 800, -200, 800, 200, new Dictionary<int, ushort> {
            [' '] = 500, [text[0]] = (ushort)width, [text[1]] = (ushort)width, [0x6F22] = 1000
        });
        double[] starts = Letters(text, true, null, font: font, kerned: true).Select(letter => letter.StartBaseLine.X).ToArray();
        Assert.Equal(width / 50D, starts[1] - starts[0], 1);
    }

    // Two opening marks that closed up touch each other, so the line takes the room before the first one. A closing mark leaves the room before the
    // opening one after it, which can give that up as well. These are the positions of Word's own PDF.
    [Theory]
    [InlineData("\u300C\u300C", 162, 12D, 10D)]
    [InlineData("\u300C\u300C", 180, 10D, 10D)]
    [InlineData("\u3002\u300C", 162, 20D, 2D)]
    [InlineData("\u3002\u300C", 180, 20D, 0D)]
    public void ClosedUpMarksGiveUpOnlyTheRoomTheyHave(string marks, int width, double before, double between) {
        double[] line = FirstLine(Letters("\u6F22\u6F22\u6F22" + marks + new string('\u6F22', 14), true, null, justified: (width + 20, true, false), modern: true, kerned: true)).ToArray();
        Assert.Equal((before, between), (Math.Round(line[3] - line[2], 1), Math.Round(line[4] - line[3], 1)));
    }

    // Windows thickens a font without a bold face and widens each letter by a unit of the em square, here 1/256 of 20 points.
    [Theory]
    [InlineData(256, 20D * 257D / 256D)]
    [InlineData(1000, 20D)]
    public void ThickenedLettersOfACoarseFontAreAUnitWider(int unitsPerEm, double advance) {
        byte[] font = ManagedTextShapingTestAssets.CreateFontWithUniformAdvance((ushort)unitsPerEm, (ushort)unitsPerEm, blankSpace: true, ' ', 0x6F22);
        double[] starts = Letters(new string('\u6F22', 11), true, null, font: font, bold: true).Select(letter => letter.StartBaseLine.X).ToArray();
        Assert.Equal(advance, (starts[10] - starts[0]) / 10D, 2);
    }

    // A letter that the coarse font lacks comes from another font and keeps the width it has there.
    [Fact]
    public void ThickenedLettersOfAnotherFontKeepTheirWidth() {
        using WordDocument document = WordDocument.Create();
        document.AddParagraph("AA\u0416\u0416").EditRun(run => run.RunProperties = new W.RunProperties(
            new W.RunFonts { Ascii = "Contoso Kaiti", HighAnsi = "Contoso Kaiti", EastAsia = "Contoso Kaiti" }, new W.Bold(), new W.FontSize { Val = "40" }));
        var options = new PdfCreateOptions();
        options.RegisterNamedFontFamily(new PdfEmbeddedFontFamily("Contoso Kaiti", ManagedTextShapingTestAssets.CreateFontWithUniformAdvance(256, 256, ' ', 'A')));
        options.RegisterEmbeddedFontFallbacks(new PdfEmbeddedFontFallbackSet(new[] { new PdfEmbeddedFontFallbackCandidate(
            new PdfEmbeddedFontFamily("Fallback", ManagedTextShapingTestAssets.CreateFontWithUniformAdvance(1000, 1000, ' ', 0x0416))) }));
        using var pdf = PdfPigDocument.Open(document.ToPdf(new WordPdfExportOptions { IncludePageNumbers = false, PdfOptions = options })
            .ToBytes(new PdfSaveOptions { LossPolicy = OfficeIMO.OfficeLossPolicy.Report }));
        double[] starts = pdf.GetPage(1).Letters.Select(letter => letter.StartBaseLine.X).ToArray();
        Assert.Equal(20D * 257D / 256D, starts[1] - starts[0], 2);
        Assert.Equal(20D, starts[3] - starts[2], 2);
    }

    // A mark that the coarse font lacks takes its letter along to the other font, where neither is widened.
    [Fact]
    public void ThickenedLetterStaysWithItsMark() {
        using WordDocument document = WordDocument.Create();
        document.AddParagraph("A\u0301A\u0301").EditRun(run => run.RunProperties = new W.RunProperties(
            new W.RunFonts { Ascii = "Contoso Kaiti", HighAnsi = "Contoso Kaiti", EastAsia = "Contoso Kaiti" }, new W.Bold(), new W.FontSize { Val = "40" }));
        var options = new PdfCreateOptions();
        options.RegisterNamedFontFamily(new PdfEmbeddedFontFamily("Contoso Kaiti", ManagedTextShapingTestAssets.CreateFontWithUniformAdvance(256, 256, ' ', 'A')));
        options.RegisterEmbeddedFontFallbacks(new PdfEmbeddedFontFallbackSet(new[] { new PdfEmbeddedFontFallbackCandidate(
            new PdfEmbeddedFontFamily("Fallback", ManagedTextShapingTestAssets.CreateFontWithUniformAdvance(1000, 1000, ' ', 'A', 0x0301))) }));
        using var pdf = PdfPigDocument.Open(document.ToPdf(new WordPdfExportOptions { IncludePageNumbers = false, PdfOptions = options })
            .ToBytes(new PdfSaveOptions { LossPolicy = OfficeIMO.OfficeLossPolicy.Report }));
        Assert.Single(pdf.GetPage(1).Letters.Select(letter => letter.FontName).Distinct());
    }

    // The unit is that of the size the letter is drawn with, which is smaller for raised text.
    [Fact]
    public void ThickenedRaisedLettersAreAUnitOfTheirOwnSizeWider() {
        byte[] font = ManagedTextShapingTestAssets.CreateFontWithUniformAdvance(256, 256, blankSpace: true, ' ', 0x6F22);
        double Advance(bool bold) {
            double[] starts = Letters(new string('\u6F22', 11), true, null, font: font, bold: bold, raised: true).Select(letter => letter.StartBaseLine.X).ToArray();
            return (starts[10] - starts[0]) / 10D;
        }
        Assert.Equal(257D / 256D, Advance(true) / Advance(false), 3);
    }

    // Without rules for its language, a line also ends between a letter or digit and a full-width mark.
    [Theory]
    [InlineData("\u6F22AAA\u3002AAA")]
    [InlineData("\u6F22111\u3002111")]
    public void LinesBreakBetweenLettersAndFullWidthMarksOfOtherLanguages(string text) =>
        Assert.Equal(4, FirstLine(Letters(text, true, null, justified: (85, false, false), left: true, mode: "15", language: "en-US")).Count);

    // Up to Word 2007 an unspaced stretch of ideographs is one word without an East Asian default font, so it starts on the next line.
    [Theory]
    [InlineData(true, null, true)]
    [InlineData(false, null, false)]
    [InlineData(false, "14", true)]
    [InlineData(false, "15", true)]
    public void LinesBreakBetweenIdeographsUnlessAnOlderDocumentHasALatinDefaultFont(bool eastAsian, string? mode, bool breaks) {
        string text = new string('A', 15) + " " + new string('\u6F22', 20);
        var letters = Letters(text, eastAsian, null, mode: mode);
        double firstLine = letters.Max(letter => letter.StartBaseLine.Y);
        Assert.Equal(breaks, letters.Any(letter => letter.Value == "\u6F22" && letter.StartBaseLine.Y > firstLine - 1D));
        Assert.Equal(20, letters.Count(letter => letter.Value == "\u6F22"));
    }

    // A line of 22 characters: the Latin word does not fit after the ideographs and moves to the next line whole.
    [Fact]
    public void LatinWordAfterIdeographsStaysWholeAtTheLineEnd() {
        var letters = Letters(new string('\u6F22', 20) + "AAAA" + new string('\u6F22', 3), true, null);
        Assert.Equal(27, letters.Count);
        Assert.Single(letters.Where(letter => letter.Value == "A").Select(letter => Math.Round(letter.StartBaseLine.Y)).Distinct());
    }

    // Every character is 20 points wide, a mark can give up 10 and the space beside a Latin letter 2.5 of its 5.
    // A justified line ends at the right edge, and a hanging mark stands past it.
    // An opening mark gives up the room after the character before it, so one that starts the line or follows a space gives up none.
    [Theory]
    [InlineData("\u300C\u6F22\u6F22\u6F22\u6F22\u6F22\u6F22", 74, true, true, 3, 74D)]
    [InlineData("\u6F22\u300C\u6F22\u6F22\u6F22\u6F22\u6F22", 74, true, true, 4, 74D)]
    [InlineData("\u6F22 \u300C\u6F22\u6F22\u6F22\u6F22\u6F22", 94, true, true, 3, 94D)]
    [InlineData("\u6F22\u6F22\u3001\u6F22\u6F22\u6F22\u6F22\u6F22", 118, true, true, 6, 118D)]
    [InlineData("\u6F22\u6F22\u3001\u6F22\u6F22\u6F22\u6F22\u6F22", 118, false, true, 5, 118D)]
    [InlineData("\u6F22\u6F22\u6F22A\u6F22\u6F22\u6F22\u6F22", 126, true, true, 6, 126D)]
    [InlineData("\u6F22\u6F22\u6F22\u6F22\u6F22\u3002\u6F22\u6F22\u6F22", 100, false, true, 6, 120D)]
    [InlineData("\u6F22\u6F22\u6F22\u6F22\u6F22\u3002\u6F22\u6F22\u6F22", 100, false, false, 4, 100D)]
    public void JustifiedEastAsianLineSqueezesItsMarksAndGapsOrHangsItsLastMark(string text, int width, bool compress, bool overflow, int characters, double end) {
        var letters = Letters(text, true, null, justified: (width, compress, overflow));
        double first = letters.Max(letter => letter.StartBaseLine.Y);
        var line = letters.Where(letter => letter.StartBaseLine.Y > first - 1D).ToList();
        Assert.Equal(characters, line.Count);
        Assert.Equal(end, line.Max(letter => letter.StartBaseLine.X) + 20D - line.Min(letter => letter.StartBaseLine.X), 0);
    }

    // With WordPerfect justification too, the mark gives up the two points once and the line still ends at the edge.
    [Fact]
    public void WordPerfectJustificationSqueezesAnEastAsianMarkOnce() {
        var letters = Letters("\u6F22\u6F22\u3001\u6F22\u6F22\u6F22\u6F22\u6F22", true, null, justified: (118, true, true), wordPerfect: true);
        double first = letters.Max(letter => letter.StartBaseLine.Y);
        var line = letters.Where(letter => letter.StartBaseLine.Y > first - 1D).Select(letter => letter.StartBaseLine.X).ToList();
        Assert.Equal(6, line.Count);
        Assert.Equal(118D, line.Max() + 20D - line.Min(), 0);
    }

    // An ideographic space at the end of a full line hangs past it, and the next line starts with the character after it.
    [Fact]
    public void IdeographicSpaceHangsPastTheLineEnd() {
        var letters = Letters("AAAAA\u3000AAA", false, null, justified: (100, false, true))
            .Where(letter => !string.IsNullOrWhiteSpace(letter.Value)).ToList();
        var lines = letters.GroupBy(letter => Math.Round(letter.StartBaseLine.Y)).OrderByDescending(line => line.Key).ToList();
        Assert.Equal(new[] { 5, 3 }, lines.Select(line => line.Count()));
        Assert.Equal(lines[0].Min(letter => letter.StartBaseLine.X), lines[1].Min(letter => letter.StartBaseLine.X), 1);
    }

    // A combining mark belongs to the space before it, so the two start the next line together.
    [Fact]
    public void WideSpaceWithACombiningMarkStaysWhole() {
        var letters = Letters("AAAAA\u2002\u0301AAA", false, null, justified: (100, false, true));
        double first = letters.Max(letter => letter.StartBaseLine.Y);
        Assert.Equal("AAAAA", string.Concat(letters.Where(letter => letter.StartBaseLine.Y > first - 1D).Select(letter => letter.Value)));
    }

    // A mark of a larger run gives up half of its own size, not half of the size of the character before it.
    [Fact]
    public void JustifiedEastAsianLineSqueezesALargerOpeningMarkByItsOwnSize() {
        var letters = Letters("\u6F22", true, null, justified: (80, true, true), larger: "\u300C\u6F22");
        Assert.Equal(3, letters.Count);
        Assert.Single(letters.Select(letter => Math.Round(letter.StartBaseLine.Y)).Distinct());
        Assert.Equal(80D, letters.Max(letter => letter.StartBaseLine.X) + 40D - letters.Min(letter => letter.StartBaseLine.X), 0);
    }

    // The only character ends the line, so nothing but the spaces can take the forty points that are left.
    [Fact]
    public void JustifiedLineEndingWithItsOnlyEastAsianCharacterStretchesItsSpaces() {
        var letters = Letters("A A \u6F22 AAAA", true, null, justified: (140, false, true));
        double first = letters.Max(letter => letter.StartBaseLine.Y);
        var line = letters.Where(letter => letter.StartBaseLine.Y > first - 1D).Select(letter => letter.StartBaseLine.X).OrderBy(x => x).ToList();
        Assert.Equal(new[] { 0D, 60D, 120D }, line.Select(x => Math.Round(x - line[0], 1)));
    }

    // Eight points are left on the first line. The spaces beside the Latin letter grow from 5 to 9 points before any other character moves.
    [Fact]
    public void JustifiedEastAsianLineStretchesTheSpaceBesideLatinTextFirst() {
        var letters = Letters("\u6F22\u6F22\u6F22A\u6F22\u6F22\u6F22\u6F22\u6F22\u6F22", true, null, justified: (118, false, true));
        double first = letters.Max(letter => letter.StartBaseLine.Y);
        var line = letters.Where(letter => letter.StartBaseLine.Y > first - 1D).Select(letter => letter.StartBaseLine.X).OrderBy(x => x).ToList();
        Assert.Equal(new[] { 0D, 20D, 40D, 69D, 98D }, line.Select(x => Math.Round(x - line[0], 1)));
    }

    // Without punctuation compression the comma keeps its width; the two spaces beside the Latin letter give up the four points.
    [Fact]
    public void JustifiedLineWithoutPunctuationCompressionSqueezesOnlyItsGaps() {
        var line = FirstLine(Letters("\u6F22\u3001\u6F22A\u6F22\u6F22\u6F22\u6F22\u6F22", true, null, justified: (126, false, true), modern: true));
        Assert.Equal(new[] { 0D, 20D, 40D, 63D, 86D, 106D }, line.Select(x => Math.Round(x - line[0], 1)));
    }

    // The space that ends the line hangs past it, so the last character before it reaches the edge.
    [Theory]
    [InlineData("AAAAA\u3000AAA", 108, false, true)]
    [InlineData("AAAAA\u3000\u3000AAA", 108, false, true)]
    [InlineData("\u6F22\u6F22\u6F22\u6F22\u6F22\u3000\u6F22\u6F22", 124, true, false)]
    public void StretchedLineReachesItsEdgeBeforeAHangingWideSpace(string text, int width, bool eastAsian, bool distributed) {
        var line = FirstLine(Letters(text, eastAsian, null, justified: (width, false, true), distributed: distributed)
            .Where(letter => !string.IsNullOrWhiteSpace(letter.Value)));
        Assert.Equal(Enumerable.Range(0, 5).Select(index => index * (width - 20D) / 4D), line.Select(x => Math.Round(x - line[0], 1)));
    }

    // Only the marks of a run with East Asian text give way; the space where such a run meets another belongs to both.
    [Theory]
    [InlineData("AAA\u2019", "\u6F22\u6F22", 96, 4, 80D)]
    [InlineData("\u6F22\u6F22", "A\u2019", 76, 2, null)]
    [InlineData("AAA", "\u6F22\u6F22", 103, 5, 103D)]
    [InlineData("\u6F22 ", "AA\u2019", 96, 1, null, false, true)]
    public void LineOfSeveralRunsTakesOnlyTheTextItCanSqueeze(string first, string second, int width, int characters, double? end, bool compress = true, bool hang = false) {
        var line = FirstLine(Letters(first, true, null, justified: (width, compress, hang), afterEmptyRun: second).Where(letter => letter.Value.Trim().Length > 0));
        Assert.Equal(characters, line.Count);
        if (end is { } edge) Assert.Equal(edge, line[line.Count - 1] + 20D - line[0], 0);
    }

    // Without automatic spaces the letter's own spacing of a point is all there is between it and the ideographs.
    [Fact]
    public void AuthoredSpacingIsNoAutomaticSpaceToSqueeze() =>
        Assert.Equal(5, FirstLine(Letters("\u6F22\u6F22\u6F22A\u6F22\u6F22\u6F22\u6F22", true, false, justified: (122, true, true), tracked: true)).Count);

    // Ideographs outside the first plane and compatibility ideographs squeeze a line as the common ones do.
    [Theory]
    [InlineData("\U00020000")]
    [InlineData("\uF900")]
    public void EveryIdeographFollowsTheEastAsianPunctuationRules(string ideograph) {
        foreach ((string text, int width) in new[] { ("\u6F22\u6F22\u2019\u6F22\u6F22\u6F22\u6F22\u6F22", 118), ("\u6F22\u6F22\u6F22A\u6F22\u6F22\u6F22\u6F22", 126) }) {
            List<double> common = FirstLine(Letters(text, true, null, justified: (width, true, true)));
            List<double> other = FirstLine(Letters(text.Replace("\u6F22", ideograph), true, null, justified: (width, true, true)));
            Assert.Equal(6, common.Count);
            Assert.Equal(common.Select(x => Math.Round(x, 1)), other.Select(x => Math.Round(x, 1)));
        }
    }

    // A balanced space beside East Asian text is half as wide as a character, whatever the font's space is.
    [Theory]
    [InlineData(true, 30D)]
    [InlineData(false, 40D)]
    public void BalancedSpaceBesideIdeographsIsHalfACharacterWide(bool balanced, double advance) {
        double[] starts = Letters("\u6F22 \u6F22", true, null, balanced: balanced).Select(letter => letter.StartBaseLine.X).ToArray();
        Assert.Equal(advance, starts[1] - starts[0], 1);
    }

    // Two spaces between letters are balanced in any text of a document whose default East Asian font is one, whatever font the text
    // names itself. Times New Roman there makes them as wide as the average character of the letters' font.
    [Theory]
    [InlineData(true, Family, 40D)]
    [InlineData(true, "Arial", 40D)]
    [InlineData(true, "Times New Roman", 36D)]
    [InlineData(false, Family, 60D)]
    public void BalancedSpacesFollowTheDefaultEastAsianFont(bool eastAsian, string runFont, double advance) {
        byte[] font = ManagedTextShapingTestAssets.CreateFontWithLayoutMetrics(1000, 800, -200, 800, 200,
            new Dictionary<int, ushort> { [' '] = 1000, ['A'] = 1000 }, averageAdvance: 400);
        double[] starts = Letters("A  A", eastAsian, null, balanced: true, font: font, runEastAsia: runFont).Select(letter => letter.StartBaseLine.X).ToArray();
        Assert.Equal(advance, starts[1] - starts[0], 1);
    }

    // The space between the last ideograph and the Latin word that moves to the next line takes no room.
    [Fact]
    public void LineEndsWithoutTheSpaceBesideLatinText() {
        var line = FirstLine(Letters("\u6F22\u6F22\u6F22\u6F22\u6F22AAAA", true, null, justified: (100, false, true), modern: true));
        Assert.Equal(new[] { 0D, 20D, 40D, 60D, 80D }, line.Select(x => Math.Round(x - line[0], 1)));
    }

    // The same characters end the same line whether they are in one run or in two.
    [Theory]
    [InlineData("\u6F22\u6F22\u3001", "\u6F22\u6F22\u6F22\u6F22\u6F22", 118, true)]
    [InlineData("\u6F22\u6F22\u6F22", "\u6F22\u6F22\u3002\u6F22\u6F22", 100, false)]
    [InlineData("\u6F22\u6F22\u6F22\u6F22\u6F22", "\u3002\u6F22\u6F22", 100, false)]
    public void MarksFitALineAcrossRuns(string first, string second, int width, bool compress) {
        var joined = FirstLine(Letters(first + second, true, null, justified: (width, compress, true), modern: true));
        var split = FirstLine(Letters(first, true, null, justified: (width, compress, true), modern: true, afterEmptyRun: second));
        Assert.Equal(6, joined.Count);
        Assert.Equal(joined.Select(x => Math.Round(x, 1)), split.Select(x => Math.Round(x, 1)));
    }

    // A full stop hangs past the edge together with the ideographic space after it.
    [Fact]
    public void MarkBeforeAnIdeographicSpaceHangs() {
        var line = FirstLine(Letters("\u6F22\u6F22\u6F22\u6F22\u6F22\u3002\u3000\u6F22\u6F22", true, null, justified: (100, false, true), modern: true)
            .Where(letter => !string.IsNullOrWhiteSpace(letter.Value)));
        Assert.Equal(new[] { 0D, 20D, 40D, 60D, 80D, 100D }, line.Select(x => Math.Round(x - line[0], 1)));
    }


    // Wide spaces at the line end take no room there, also when a run ends between them.
    [Theory]
    [InlineData("\u6F22\u6F22\u6F22\u6F22\u6F22\u3000", "\u3000\u6F22\u6F22", 5)]
    [InlineData("\u6F22\u6F22\u6F22\u6F22\u6F22\u3002\u3000", "\u3000\u6F22\u6F22", 6)]
    public void WideSpacesAcrossRunsEndTheLine(string first, string second, int drawn) {
        double[] Line(string text, string? next) => FirstLine(Letters(text, true, null, justified: (100, false, true), modern: true, afterEmptyRun: next)
            .Where(letter => !string.IsNullOrWhiteSpace(letter.Value))).Select(x => Math.Round(x, 1)).ToArray();
        double[] joined = Line(first + second, null);
        Assert.Equal(drawn, joined.Length);
        Assert.Equal(joined, Line(first, second));
    }

    // The pair that meets at the end of the first run is kerned, so the line holds as much as it does in one run.
    [Fact]
    public void LineEndsCountTheKerningBetweenRuns() {
        byte[] font = ManagedTextShapingTestAssets.CreateFontWithFontUnitKerning(1000, 0x6F22, 0x8A9E, -300);
        double[] Line(int width, string text, string? next) => FirstLine(Letters(text, true, null, afterEmptyRun: next, justified: (width, false, false),
            modern: true, left: true, font: font, kerned: true)).Select(x => Math.Round(x, 1)).ToArray();
        for (int width = 30; width <= 60; width += 3)
            Assert.Equal(Line(width, "\u6F22\u6F22\u6F22\u8A9E\u6F22\u6F22\u6F22\u6F22", null), Line(width, "\u6F22\u6F22\u6F22", "\u8A9E\u6F22\u6F22\u6F22\u6F22"));
    }

    // Word does not know this default font, so its character set in the font table tells whether it is an East Asian one.
    [Theory]
    [InlineData("86", 5D)]
    [InlineData("00", 0D)]
    public void FontTableTellsWhetherAnUnknownDefaultFontIsEastAsian(string charset, double gap) {
        double Step(string text) {
            double[] starts = Letters(text, false, null, defaultFont: ("Contoso Kaiti", charset)).Select(letter => letter.StartBaseLine.X).ToArray();
            return starts[1] - starts[0];
        }
        Assert.Equal(gap, Step("\u6F22A") - Step("\u6F22\u6F22"), 1);
    }

    // Each font has its own character width, which tells the one that drew the ideographs.
    [Fact]
    public void CharactersTheirFontsLackUseYuGothicBeforeJhengHei() {
        using WordDocument document = WordDocument.Create();
        document.AddParagraph("\u6F22\u6F22").EditRun(run => run.RunProperties = new W.RunProperties(
            new W.RunFonts { Ascii = "Contoso Kaiti", HighAnsi = "Contoso Kaiti", EastAsia = "Contoso Kaiti" }, new W.FontSize { Val = "40" }));
        var options = new PdfCreateOptions();
        foreach ((string name, ushort width, int character) in new[] { ("MS Mincho", (ushort)1000, 0x3042), ("Yu Gothic", (ushort)900, 0x6F22), ("Microsoft JhengHei", (ushort)800, 0x6F22) })
            options.RegisterNamedFontFamily(new PdfEmbeddedFontFamily(name, ManagedTextShapingTestAssets.CreateFontWithUniformAdvance(1000, width, ' ', character)));
        using var pdf = PdfPigDocument.Open(document.ToPdf(new WordPdfExportOptions { IncludePageNumbers = false, PdfOptions = options })
            .ToBytes(new PdfSaveOptions { LossPolicy = OfficeIMO.OfficeLossPolicy.Report }));
        double[] starts = pdf.GetPage(1).Letters.Where(letter => letter.Value == "\u6F22").Select(letter => letter.StartBaseLine.X).ToArray();
        Assert.Equal(18D, starts[1] - starts[0], 1);
    }

    // The font table's family decides only beside a Latin alternate; Word draws no Japanese font with that alternate itself.
    [Theory]
    [InlineData(null, "roman", "Yu Gothic")]
    [InlineData("Contoso Mincho", "roman", "Yu Gothic")]
    [InlineData(null, "modern", "Yu Gothic")]
    [InlineData("Times New Roman", "roman", "HGPMinchoE")]
    [InlineData("Times New Roman", "modern", "MS Mincho")]
    [InlineData("Times New Roman", "swiss", "Yu Gothic")]
    [InlineData("Contoso Installed", "roman", "Contoso Installed")]
    [InlineData("Times New Roman", "roman", "Hiragino Mincho ProN", WordPdfWordEdition.WordForMac)]
    public void MissingJapaneseFontTakesTheFontWordPicks(string? alternate, string family, string expected, WordPdfWordEdition edition = WordPdfWordEdition.WordForWindows) {
        string[] fonts = { "Yu Gothic", "HGPMinchoE", "MS Mincho", "MS Gothic", "Times New Roman", "Contoso Installed", "Hiragino Mincho ProN" };
        using WordDocument document = WordDocument.Create();
        var entry = new W.Font { Name = "Contoso Missing" };
        if (alternate != null) entry.Append(new W.AltName { Val = alternate });
        entry.Append(new W.FontCharSet { Val = "80" }, new W.FontFamily { Val = new W.FontFamilyValues(family) });
        WordPartXml.EditFonts(document, table => table.AppendChild(entry));
        document.AddParagraph("AA\u6F22\u6F22").EditRun(run => run.RunProperties = new W.RunProperties(
            new W.RunFonts { Ascii = "Contoso Missing", HighAnsi = "Contoso Missing", EastAsia = "Contoso Missing" }, new W.FontSize { Val = "40" }));
        var options = new PdfCreateOptions();
        for (int index = 0; index < fonts.Length; index++)
            options.RegisterNamedFontFamily(new PdfEmbeddedFontFamily(fonts[index],
                ManagedTextShapingTestAssets.CreateFontWithUniformAdvance(1000, (ushort)(500 + index * 100), ' ', 'A', 0x6F22)));
        using var pdf = PdfPigDocument.Open(document.ToPdf(new WordPdfExportOptions { IncludePageNumbers = false, PdfOptions = options, WordEdition = edition })
            .ToBytes(new PdfSaveOptions { LossPolicy = OfficeIMO.OfficeLossPolicy.Report }));
        double Step(string text) {
            double[] starts = pdf.GetPage(1).Letters.Where(letter => letter.Value == text).Select(letter => letter.StartBaseLine.X).ToArray();
            return starts[1] - starts[0];
        }
        double width = 20D * (500 + Array.IndexOf(fonts, expected) * 100) / 1000D;
        Assert.Equal(width, Step("A"), 1);
        Assert.Equal(width, Step("\u6F22"), 1);
    }

    // Languages without rules for these marks let them start a line, and so does a paragraph that turns the rules off, from Word 2013 on.
    [Theory]
    [InlineData("zh-CN", null, "15", 4)]
    [InlineData("en-US", null, "15", 5)]
    [InlineData("en-US", null, "14", 5)]
    [InlineData("zh-CN", false, "15", 5)]
    [InlineData("zh-CN", false, "14", 4)]
    public void MarksStartALineWhenTheLanguageHasNoRulesForThem(string language, bool? kinsoku, string mode, int characters) {
        var line = FirstLine(Letters("\u6F22\u6F22\u6F22\u6F22\u6F22\u3002\u6F22\u6F22", true, null, justified: (100, false, false),
            left: true, mode: mode, language: language, kinsoku: kinsoku));
        Assert.Equal(characters, line.Count);
    }

    // The hyphen needs room of its own: an ideograph, the space beside Latin text and two letters are 65 points wide, 85 with it.
    // A part of a word that fills the line by itself shows no hyphen, as in Word.
    [Theory]
    [InlineData("\u6F22AA\u00ADAA", 70, "\u6F22|AA-|AA")]
    [InlineData("\u6F22AA\u00ADAA", 90, "\u6F22AA-|AA")]
    [InlineData("AA\u00ADAA", 50, "AA|AA")]
    [InlineData("AA\u00ADAA", 70, "AA-|AA")]
    public void LineEndsAtAnOptionalHyphenOnlyWithRoomForIt(string text, int width, string expected) {
        var letters = Letters(text, true, null, justified: (width, false, false), modern: true, left: true);
        Assert.Equal(expected, string.Join("|", letters.GroupBy(letter => Math.Round(letter.StartBaseLine.Y)).OrderByDescending(line => line.Key)
            .Select(line => string.Concat(line.OrderBy(letter => letter.StartBaseLine.X).Select(letter => letter.Value)).Replace('\u00AD', '-'))));
        Assert.All(letters, letter => Assert.True(letter.StartBaseLine.X < 50D + width - 19D, $"{letter.Value} starts at {letter.StartBaseLine.X}."));
    }

    // Two ideographs, the space beside Latin text and two letters are 85 points wide, 105 with the hyphen, but 89 with the narrow letter
    // after it instead. The line takes that letter although it has no room for the hyphen before it.
    [Fact]
    public void LineEndsAfterAnOptionalHyphenItHasNoRoomToShow() {
        const string Text = "\u6F22\u6F22AA\u00ADi\u6F22";
        byte[] font = ManagedTextShapingTestAssets.CreateFontWithScalarAdvances(new Dictionary<int, ushort> {
            [' '] = 1000, ['-'] = 1000, ['A'] = 1000, ['i'] = 200, [0x00AD] = 1000, [0x6F22] = 1000
        }, blankScalars: new[] { (int)' ' });
        var letters = Letters(Text, true, null, justified: (97, false, false), modern: true, left: true, font: font);
        Assert.Equal("\u6F22\u6F22AAi|\u6F22", string.Join("|", letters.GroupBy(letter => Math.Round(letter.StartBaseLine.Y)).OrderByDescending(line => line.Key)
            .Select(line => string.Concat(line.OrderBy(letter => letter.StartBaseLine.X).Select(letter => letter.Value)))));
    }

    // The space after a line that the ideographs fill to its end takes no line of its own.
    [Fact]
    public void SpaceAfterAFullLineLeavesNoEmptyLine() {
        Assert.Equal(Below("\u6F22\u6F22\u6F22\u6F22"), Below("\u6F22\u6F22 \u6F22\u6F22"), 1);

        static double Below(string text) {
            var letters = Letters(text, true, null, justified: (40, false, false), modern: true, left: true);
            return letters.Max(letter => letter.StartBaseLine.Y) - letters.Min(letter => letter.StartBaseLine.Y);
        }
    }

    // Balanced documents space Latin words apart with wide spaces where two stand together, and a justified line shares its room among them.
    [Theory]
    [InlineData("A  A  A  AAAAAAA", true)]
    [InlineData("A  A A  AAAAAAA", true)]
    [InlineData("A  A  A  AAAAAAA", false)]
    public void JustifiedLatinLineStretchesItsWideSpaces(string text, bool balanced) {
        var line = FirstLine(Letters(text, true, null, balanced: balanced, justified: (170, false, false), modern: true));
        Assert.Equal(3, line.Count);
        Assert.Equal(150D, line[2] - line[0], 1);
    }

    private static List<double> FirstLine(IEnumerable<UglyToad.PdfPig.Content.Letter> letters) {
        var all = letters.ToList();
        double first = all.Max(letter => letter.StartBaseLine.Y);
        return all.Where(letter => letter.StartBaseLine.Y > first - 1D).Select(letter => letter.StartBaseLine.X).OrderBy(x => x).ToList();
    }

    private static IReadOnlyList<UglyToad.PdfPig.Content.Letter> Letters(string text, bool eastAsian, bool? digitSpacing,
        bool condensed = false, bool balanced = false, string? afterEmptyRun = null,
        (int Width, bool Compress, bool Overflow)? justified = null, bool wordPerfect = false, string? larger = null,
        bool modern = false, bool distributed = false, bool left = false, string? mode = null, string language = "zh-CN", bool? kinsoku = null, (string Name, string Charset)? defaultFont = null, bool tracked = false, byte[]? font = null, bool kerned = false,
        bool bold = false, int grid = 0, bool raised = false, int? pageReference = null, string runEastAsia = Family) {
        using WordDocument document = WordDocument.Create();
        WordPartXml.EditSettings(document, settings => {
            settings.RemoveAllChildren<W.ThemeFontLanguages>();
            settings.RemoveAllChildren<W.Compatibility>();
            if (justified is { } marks) {
                settings.RemoveAllChildren<W.CharacterSpacingControl>();
                settings.AddChild(new W.CharacterSpacingControl { Val = marks.Compress ? W.CharacterSpacingValues.CompressPunctuation : W.CharacterSpacingValues.DoNotCompress });
            }
            settings.AddChild(balanced ? new W.Compatibility(new W.BalanceSingleByteDoubleByteWidth()) : new W.Compatibility());
            if (modern || mode is not null) settings.GetFirstChild<W.Compatibility>()!.AppendChild(new W.CompatibilitySetting {
                Name = W.CompatSettingNameValues.CompatibilityMode, Uri = "http://schemas.microsoft.com/office/word", Val = mode ?? "15"
            });
            if (wordPerfect) settings.GetFirstChild<W.Compatibility>()!.PrependChild(new W.WordPerfectJustification());
        });
        WordPartXml.EditStyles(document, styles => {
            W.RunPropertiesBaseStyle defaults = styles.DocDefaults!.RunPropertiesDefault!.RunPropertiesBaseStyle!;
            defaults.RunFonts = new W.RunFonts { Ascii = Family, HighAnsi = Family, EastAsia = defaultFont?.Name ?? (eastAsian ? Family : "Arial") };
            defaults.Languages = new W.Languages { Val = "en-US", EastAsia = language };
        });
        if (defaultFont is { } unknown) WordPartXml.EditFonts(document, fonts =>
            fonts.AppendChild(new W.Font(new W.FontCharSet { Val = unknown.Charset }) { Name = unknown.Name }));
        WordParagraph paragraph = document.AddParagraph(text);
        paragraph.EditRun(run => run.RunProperties = new W.RunProperties(
            new W.RunFonts { Ascii = Family, HighAnsi = Family, EastAsia = runEastAsia }, new W.FontSize { Val = "40" }));
        if (bold) paragraph.EditRun(run => run.RunProperties!.InsertBefore(new W.Bold(), run.RunProperties.GetFirstChild<W.FontSize>()));
        if (grid != 0) WordPartXml.EditSectionProperties(document.Sections[0], section => {
            section.RemoveAllChildren<W.DocGrid>();
            section.AppendChild(new W.DocGrid { Type = W.DocGridValues.LinesAndChars, LinePitch = 360, CharacterSpace = grid });
        });
        if (raised) paragraph.EditRun(run => run.RunProperties!.AppendChild(new W.VerticalTextAlignment { Val = W.VerticalPositionValues.Superscript }));
        if (kerned) paragraph.EditRun(run => run.RunProperties!.InsertBefore(new W.Kern { Val = 2U }, run.RunProperties.GetFirstChild<W.FontSize>()));
        if (condensed) paragraph.EditRun(run => run.RunProperties!.InsertBefore(new W.Spacing { Val = -40 }, run.RunProperties.GetFirstChild<W.FontSize>()));
        if (tracked) {
            paragraph.EditRun(run => run.RunProperties!.InsertBefore(new W.Spacing { Val = 20 }, run.RunProperties.GetFirstChild<W.FontSize>()));
            paragraph.Edit(p => (p.ParagraphProperties ??= new W.ParagraphProperties()).AddChild(new W.AutoSpaceDE { Val = false }));
        }
        if (digitSpacing is { } digits) paragraph.Edit(p => (p.ParagraphProperties ??= new W.ParagraphProperties())
            .AddChild(new W.AutoSpaceDN { Val = digits }));
        if (justified is { } page) {
            document.Sections[0].PageSetup.Size.Width = OfficeIMO.OfficeLength.Points(page.Width + 100D);
            document.Sections[0].PageSetup.Margins.Left = document.Sections[0].PageSetup.Margins.Right = OfficeIMO.OfficeLength.Points(50D);
        }
        if (justified is { } frame) paragraph.Edit(p => {
            W.ParagraphProperties properties = p.ParagraphProperties ??= new W.ParagraphProperties();
            if (kinsoku is { } keepsMarks) properties.AddChild(new W.Kinsoku { Val = keepsMarks });
            properties.AddChild(new W.OverflowPunctuation { Val = frame.Overflow });
            properties.AddChild(new W.Justification { Val = left ? W.JustificationValues.Left : distributed ? W.JustificationValues.Distribute : W.JustificationValues.Both });
        });
        // An optional hyphen is an element of its own; the character is drawn like an ordinary hyphen.
        if (text.IndexOf('\u00AD') >= 0) paragraph.EditRun(run => {
            run.RemoveAllChildren<W.Text>();
            string[] parts = text.Split('\u00AD');
            for (int index = 0; index < parts.Length; index++) {
                if (index > 0) run.Append(new W.SoftHyphen());
                run.Append(new W.Text(parts[index]));
            }
        });
        if (afterEmptyRun != null) paragraph.Edit(p => {
            W.Run first = p.GetFirstChild<W.Run>()!;
            W.Run Copy(string value) => new((W.RunProperties)first.RunProperties!.CloneNode(true), new W.Text(value));
            p.Append(Copy(string.Empty), Copy(afterEmptyRun));
        });
        // The field stores page 1, and its bookmark is on the page given.
        if (pageReference is { } target) {
            paragraph.Edit(p => {
                W.Run first = p.GetFirstChild<W.Run>()!;
                W.Run Copy(string value) => new((W.RunProperties)first.RunProperties!.CloneNode(true), new W.Text(value));
                p.Append(new W.SimpleField(Copy("1")) { Instruction = " PAGEREF target " }, Copy(text));
            });
            for (int number = 2; number <= target; number++) document.AddParagraph("A").Edit(p => {
                p.ParagraphProperties = new W.ParagraphProperties(new W.PageBreakBefore());
                if (number == target) p.PrependChild(new W.BookmarkStart { Id = "7", Name = "target" });
                if (number == target) p.AppendChild(new W.BookmarkEnd { Id = "7" });
            });
        }
        if (larger != null) paragraph.Edit(p => {
            var properties = (W.RunProperties)p.GetFirstChild<W.Run>()!.RunProperties!.CloneNode(true);
            properties.GetFirstChild<W.FontSize>()!.Val = "80";
            p.Append(new W.Run(properties, new W.Text(larger)));
        });
        var options = new PdfCreateOptions { ResourcePolicy = PdfResourcePolicy.CreatePortableDeterministic() };
        options.RegisterNamedFontFamily(new PdfEmbeddedFontFamily(Family,
            font ?? ManagedTextShapingTestAssets.CreateFontWithUniformAdvance(1000, 1000, blankSpace: true, ' ', '-', '1', 'A', 0x00AD, 0x0301, 0x2002, 0x2019, 0x3000, 0x3001, 0x3002, 0x300C, 0x3131, 0x6F22, 0xAC00, 0xF900, 0x20000)));
        using var pdf = PdfPigDocument.Open(document.ToPdf(new WordPdfExportOptions { IncludePageNumbers = false, PdfOptions = options })
            .ToBytes(new PdfSaveOptions { LossPolicy = OfficeIMO.OfficeLossPolicy.Report }));
        return pdf.GetPage(1).Letters.Where(letter => letter.Value != " ").ToArray();
    }
}
