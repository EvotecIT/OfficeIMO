using OfficeIMO.Drawing;
using OfficeIMO.Pdf;
using OfficeIMO.TestAssets;
using UglyToad.PdfPig.Content;
using PdfPigDocument = UglyToad.PdfPig.PdfDocument;
using Xunit;

namespace OfficeIMO.Tests.Pdf;

public sealed class PdfCrossRunKerningTests {
    [Fact]
    public void OptionalBreaksKeepCrossRunKerningSourceIndicesAndPaintPositions() {
        PdfTextRun Run(string text) => new PdfTextRun(text, fontSize: OfficeLength.Points(20D),
            fontFamily: ManagedTextShapingTestAssets.FamilyName)
            .WithFeatureSettings(OfficeTextFeatureSettings.Default.With("kern", 1));
        using var joined = PdfPigDocument.Open(Create(300D, OfficeAlignment.Left, Run("A\u200BVA\u200BV")));
        using var split = PdfPigDocument.Open(Create(300D, OfficeAlignment.Left, Run("A\u200BV"), Run("A\u200BV")));
        Assert.Equal(joined.GetPage(1).Letters.Select(letter => letter.StartBaseLine),
            split.GetPage(1).Letters.Select(letter => letter.StartBaseLine));
        Assert.Equal("AVAV", PdfReadDocument.Open(Create(300D, OfficeAlignment.Left, Run("A\u200BV"), Run("A\u200BV"))).ExtractText().Trim());
    }

    [Theory]
    [InlineData(-200, 29D)]
    [InlineData(200, 42D)]
    public void OversizedContinuationFitsItsBoundaryKerningInTheRemainingFrame(short adjustment, double width) {
        PdfTextRun Run(string text) => new PdfTextRun(text, fontSize: OfficeLength.Points(20D),
            fontFamily: ManagedTextShapingTestAssets.FamilyName)
            .WithFeatureSettings(OfficeTextFeatureSettings.Default.With("kern", 1));
        byte[] font = ManagedTextShapingTestAssets.CreateFontWithFontUnitKerning(1000, 'A', 'B', adjustment);
        using var joined = PdfPigDocument.Open(Create(width, OfficeAlignment.Left, new[] { Run("AABB") }, font));
        using var split = PdfPigDocument.Open(Create(width, OfficeAlignment.Left, new[] { Run("AA"), Run("BB") }, font));
        Assert.Equal(joined.GetPage(1).Letters.Select(letter => letter.StartBaseLine),
            split.GetPage(1).Letters.Select(letter => letter.StartBaseLine));
    }

    [Theory]
    [InlineData(false, 2)]
    [InlineData(true, 2)]
    [InlineData(false, 4)]
    [InlineData(true, 4)]
    public void OversizedContinuationRetainsExplicitBreakPolicies(bool hyphenate, int prefixLength) {
        int callbackCalls = 0;
        int[] Points(string token) {
            if (token != "BBBBBBBB") return Array.Empty<int>();
            callbackCalls++;
            return new[] { 2, 4, 6 };
        }
        var options = new PdfCreateOptions {
            DefaultFont = PdfStandardFont.Courier, DefaultFontSize = global::OfficeIMO.OfficeLength.Points(20D),
            PageSetup = {
                Size = new OfficePageSize(global::OfficeIMO.OfficeLength.Points(100D), global::OfficeIMO.OfficeLength.Points(250D)),
                Margins = { Left = global::OfficeIMO.OfficeLength.Points(20D), Right = global::OfficeIMO.OfficeLength.Points(20D), Top = global::OfficeIMO.OfficeLength.Points(20D), Bottom = global::OfficeIMO.OfficeLength.Points(20D) }
            }
        };
        if (hyphenate) options.TextHyphenation(Points); else options.TextLineBreaks(Points);
        byte[] bytes = PdfDocument.Create(options).Paragraph(p => p.AddRuns(new[] {
            new PdfTextRun(new string('A', prefixLength), color: global::OfficeIMO.OfficeColor.FromRgb(255, 0, 0)),
            new PdfTextRun("BBBBBBBB", color: global::OfficeIMO.OfficeColor.FromRgb(0, 0, 255))
        })).ToBytes();
        using var pdf = PdfPigDocument.Open(bytes);
        var lines = pdf.GetPage(1).Letters.Where(letter => letter.Value != " ")
            .GroupBy(letter => Math.Round(letter.StartBaseLine.Y, 2))
            .Select(group => string.Concat(group.Select(letter => letter.Value))).ToArray();
        Assert.True(callbackCalls > 0);
        Assert.Equal(prefixLength == 2
            ? hyphenate ? new[] { "AABB-", "BBBB-", "BB" } : new[] { "AABB", "BBBB", "BB" }
            : hyphenate ? new[] { "AAAA", "BBBB-", "BBBB" } : new[] { "AAAA", "BBBB", "BBBB" }, lines);
    }

    [Fact]
    public void SubstitutionContinuationGlyphsRetainTheirSourceScriptForKerning() {
        PdfTextRun Run(string text) => new PdfTextRun(text, fontSize: OfficeLength.Points(20D), fontFamily: ManagedTextShapingTestAssets.FamilyName)
            .WithFeatureSettings(OfficeTextFeatureSettings.Default.With("kern", 1));
        byte[] font = ManagedTextShapingTestAssets.CreateFontWithScriptSpecificContinuationKerning();
        var shaped = PdfTrueTypeFontProgram.Parse(font).ShapeText("A", PdfTextShapingOptions.ForRendering(
            ManagedTextShapingTestAssets.FamilyName, PdfTextShapingMode.OpenTypeLigatures,
            featureSettings: OfficeTextFeatureSettings.Default.With("kern", 1)));
        Assert.Equal(3, shaped.Glyphs.Count);
        Assert.True(shaped.Glyphs[1].HasPositioning);
        using var joined = PdfPigDocument.Open(Create(100D, OfficeAlignment.Left, new[] { Run("AA") }, font));
        using var split = PdfPigDocument.Open(Create(100D, OfficeAlignment.Left, new[] { Run("A"), Run("A") }, font));
        Assert.Equal(joined.GetPage(1).Letters.Select(letter => letter.StartBaseLine), split.GetPage(1).Letters.Select(letter => letter.StartBaseLine));
    }

    [Fact]
    public void EmptyFormattingRunsDoNotInterruptKernedWordContinuations() {
        PdfTextRun Run(string text) => new PdfTextRun(text, fontSize: OfficeLength.Points(20D), fontFamily: ManagedTextShapingTestAssets.FamilyName)
            .WithFeatureSettings(OfficeTextFeatureSettings.Default.With("kern", 1));
        Letter[] joined = Render(29D, OfficeAlignment.Left, Run("A AVA"));
        Letter[] split = Render(29D, OfficeAlignment.Left, Run("A A"), Run(""), Run("V"), Run(""), Run("A"));
        Assert.Equal(joined.Select(letter => letter.StartBaseLine), split.Select(letter => letter.StartBaseLine));
    }

    [Fact]
    public void SubstitutionContinuationGlyphsRetainTheirNominalAdvancesAcrossRuns() {
        PdfTextRun Run(string text) => new PdfTextRun(text, fontSize: OfficeLength.Points(20D), fontFamily: ManagedTextShapingTestAssets.FamilyName)
            .WithFeatureSettings(OfficeTextFeatureSettings.Default.With("kern", 1));
        byte[] font = ManagedTextShapingTestAssets.CreateFontWithMultipleSubstitution('A', scriptTag: "latn", featureTag: "liga");
        using var joined = PdfPigDocument.Open(Create(100D, OfficeAlignment.Left, new[] { Run("AA") }, font));
        using var split = PdfPigDocument.Open(Create(100D, OfficeAlignment.Left, new[] { Run("A"), Run("A") }, font));
        Assert.Equal(joined.GetPage(1).Letters.Select(letter => letter.StartBaseLine), split.GetPage(1).Letters.Select(letter => letter.StartBaseLine));
    }

    [Theory]
    [InlineData(29D)]
    [InlineData(39D)]
    public void OversizedWordsFitKernedChunksAcrossPaintBoundaries(double width) {
        PdfTextRun Run(string text) => new PdfTextRun(text, fontSize: OfficeLength.Points(20D), fontFamily: ManagedTextShapingTestAssets.FamilyName)
            .WithFeatureSettings(OfficeTextFeatureSettings.Default.With("kern", 1));
        Letter[] joined = Render(width, OfficeAlignment.Left, Run("AVAVA"));
        Letter[] split = Render(width, OfficeAlignment.Left, "AVAVA".Select(character => Run(character.ToString())).ToArray());
        Assert.Equal(joined.Select(letter => letter.StartBaseLine), split.Select(letter => letter.StartBaseLine));
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void ConsecutiveGposPairsRetainTheirLookupConsumptionAcrossRuns(bool secondRunHasTwoGlyphs) {
        PdfTextRun Run(string text) => new PdfTextRun(text, fontSize: OfficeLength.Points(20D), fontFamily: ManagedTextShapingTestAssets.FamilyName)
            .WithFeatureSettings(OfficeTextFeatureSettings.Default.With("kern", 1));
        byte[] font = ManagedTextShapingTestAssets.CreateFontWithSequencedPairPositioning();
        using var joined = PdfPigDocument.Open(Create(100D, OfficeAlignment.Left, new[] { Run("ABC") }, font));
        using var split = PdfPigDocument.Open(Create(100D, OfficeAlignment.Left,
            secondRunHasTwoGlyphs ? new[] { Run("A"), Run("BC") } : new[] { Run("A"), Run("B"), Run("C") }, font));
        Assert.Equal(joined.GetPage(1).Letters.Select(letter => letter.StartBaseLine), split.GetPage(1).Letters.Select(letter => letter.StartBaseLine));
    }

    [Theory]
    [InlineData(29D, 100D, 0D, OfficeAlignment.Left)]
    [InlineData(25D, 100D, 0D, OfficeAlignment.Left)]
    [InlineData(49D, 100D, 0D, OfficeAlignment.Right)]
    [InlineData(25D, 50D, 1D, OfficeAlignment.Center)]
    public void SplitWordsUseTheSameLineBreaksAndAlignmentAsJoinedWords(double width, double scale, double spacing, OfficeAlignment align) {
        PdfTextRun Run(string text, bool blue = false) => new PdfTextRun(text, fontSize: OfficeLength.Points(20D),
            fontFamily: ManagedTextShapingTestAssets.FamilyName, color: blue ? global::OfficeIMO.OfficeColor.FromRgb(0, 0, 255) : global::OfficeIMO.OfficeColor.FromRgb(255, 0, 0))
            .WithFeatureSettings(OfficeTextFeatureSettings.Default.With("kern", 1))
            .WithHorizontalTextScaling(scale).WithCharacterSpacing(global::OfficeIMO.OfficeLength.Points(spacing));
        Letter[] joined = Render(width, align, Run("A AVA"));
        Letter[] split = Render(width, align, Run("A A"), Run("V", blue: true), Run("A"));
        Assert.Equal(joined.Length, split.Length);
        for (int index = 0; index < joined.Length; index++) {
            Assert.Equal(joined[index].Value, split[index].Value);
            Assert.Equal(joined[index].StartBaseLine.X, split[index].StartBaseLine.X, 3);
            Assert.Equal(joined[index].StartBaseLine.Y, split[index].StartBaseLine.Y, 3);
        }
        Assert.Equal((0D, 0D, 1D), Assert.Single(split, letter => letter.Value == "V").Color.ToRGBValues());
    }

    [Theory]
    [InlineData("size")]
    [InlineData("font")]
    [InlineData("disabled")]
    [InlineData("separator")]
    [InlineData("break")]
    public void IncompatibleRunsDoNotAcquireBoundaryKerning(string boundary) {
        PdfTextRun Run(string text, string font, double size, int kern) => new PdfTextRun(text, fontSize: global::OfficeIMO.OfficeLength.Points(size), fontFamily: font)
            .WithFeatureSettings(OfficeTextFeatureSettings.Default.With("kern", kern));
        string family = ManagedTextShapingTestAssets.FamilyName;
        PdfTextRun left = Run(boundary == "separator" ? "A " : boundary == "break" ? "A\n" : "A", family, 20D, 1);
        PdfTextRun right = Run("V", boundary == "font" ? "OtherFace" : family, boundary == "size" ? 21D : 20D, boundary == "disabled" ? 0 : 1);
        Letter[] actual = Render(100D, OfficeAlignment.Left, left, right);
        var a = Assert.Single(actual, letter => letter.Value == "A");
        var v = Assert.Single(actual, letter => letter.Value == "V");
        Assert.Equal(20D, a.PointSize, 3);
        if (boundary == "break") {
            Assert.True(v.StartBaseLine.Y < a.StartBaseLine.Y);
            Assert.Equal(a.StartBaseLine.X, v.StartBaseLine.X, 3);
        } else {
            Assert.Equal(boundary == "separator" ? 20D : 10D, v.StartBaseLine.X - a.StartBaseLine.X, 3);
        }
    }

    [Fact]
    public void PairPositioningPreservesSeparateLinksAndDecoratedRuns() {
        PdfTextRun Run(string text, string uri, bool underline) => new PdfTextRun(text,
            fontSize: OfficeLength.Points(20D), fontFamily: ManagedTextShapingTestAssets.FamilyName,
            linkUri: uri, underline: underline, strikethrough: !underline)
            .WithFeatureSettings(OfficeTextFeatureSettings.Default.With("kern", 1));
        var runs = new[] { Run("A", "https://example.test/a", true), Run("V", "https://example.test/v", false), Run("A", "https://example.test/last", true) };
        using var pdf = PdfPigDocument.Open(Create(100D, OfficeAlignment.Left, runs));
        var page = pdf.GetPage(1);
        Assert.Equal("AVA", page.Text);
        Assert.Equal(3, page.GetHyperlinks().Count());
        Letter[] joined = Render(100D, OfficeAlignment.Left, Run("AVA", "https://example.test/all", true));
        Assert.Equal(joined.Select(letter => letter.StartBaseLine.X), page.Letters.Select(letter => letter.StartBaseLine.X));
    }

    private static Letter[] Render(double width, OfficeAlignment align, params PdfTextRun[] runs) {
        using var pdf = PdfPigDocument.Open(Create(width, align, runs));
        return pdf.GetPage(1).Letters.Where(letter => !string.IsNullOrWhiteSpace(letter.Value)).ToArray();
    }

    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public void LargePaintSplitWordsHaveBoundedCrossRunKerningWork(bool kern) {
        PdfTextRun[] runs = Enumerable.Range(0, 2048).Select(index => new PdfTextRun(index % 2 == 0 ? "A" : "V",
            fontSize: OfficeLength.Points(20D), fontFamily: ManagedTextShapingTestAssets.FamilyName,
            color: index % 2 == 0 ? global::OfficeIMO.OfficeColor.FromRgb(255, 0, 0) : global::OfficeIMO.OfficeColor.FromRgb(0, 0, 255))
            .WithFeatureSettings(OfficeTextFeatureSettings.Default.With("kern", kern ? 1 : 0))).ToArray();
        // Kerning between runs is measured up to a limit; the word is drawn whole on both sides of it.
        using var pdf = PdfPigDocument.Open(Create(30_000D, OfficeAlignment.Left, runs));
        Assert.Equal(2048, pdf.GetPage(1).Letters.Count);
    }

    // The last word follows one that used up what a paragraph measures of its kerning between runs.
    [Theory]
    [InlineData(-200)]
    [InlineData(200)]
    public void WordOfManyRunsStaysWithinItsLinesAfterALongOne(short adjustment) {
        PdfTextRun Run(string text) => new PdfTextRun(text, fontSize: OfficeLength.Points(20D), fontFamily: ManagedTextShapingTestAssets.FamilyName)
            .WithFeatureSettings(OfficeTextFeatureSettings.Default.With("kern", 1));
        byte[] font = ManagedTextShapingTestAssets.CreateFontWithFontUnitKerning(1000, 'A', 'B', adjustment);
        PdfTextRun[] Word(int pairs) => Enumerable.Range(0, pairs * 2).Select(index => Run(index % 2 == 0 ? "A" : "B")).ToArray();
        Letter[] Last(PdfTextRun[] before, PdfTextRun[] word) {
            using var pdf = PdfPigDocument.Open(Create(1_002D, OfficeAlignment.Left, before.Append(Run("\n")).Concat(word).ToArray(), font));
            return pdf.GetPages().SelectMany(page => page.Letters).Where(letter => !string.IsNullOrWhiteSpace(letter.Value)).Skip(before.Length).ToArray();
        }
        Letter[] actual = Last(Word(400), Word(100));
        Letter[] expected = Last(new[] { Run("A") }, new[] { Run(string.Concat(Enumerable.Repeat("AB", 100))) });
        Assert.Equal(expected.Select(letter => Math.Round(letter.StartBaseLine.X, 2)), actual.Select(letter => Math.Round(letter.StartBaseLine.X, 2)));
        Assert.All(actual, letter => Assert.True(letter.EndBaseLine.X <= 1_022.01D));
    }

    [Fact]
    public void LongKernedWordFillsEveryLine() {
        var word = new PdfTextRun(string.Concat(Enumerable.Repeat("AV", 500)), fontSize: OfficeLength.Points(20D),
            fontFamily: ManagedTextShapingTestAssets.FamilyName).WithFeatureSettings(OfficeTextFeatureSettings.Default.With("kern", 1));
        Letter[] letters = Render(3_000D, OfficeAlignment.Left, word);
        Assert.Equal(1_000, letters.Length);
        // Every line but the last has no room for one more letter, which is less than 20 points wide.
        double[] edges = letters.GroupBy(letter => Math.Round(letter.StartBaseLine.Y, 1)).OrderByDescending(line => line.Key)
            .Select(line => line.Max(letter => letter.EndBaseLine.X) - 20D).ToArray();
        Assert.True(edges.Length > 2);
        Assert.All(edges.Take(edges.Length - 1), edge => Assert.InRange(edge, 2_980D, 3_000.01D));
    }

    private static byte[] Create(double width, OfficeAlignment align, params PdfTextRun[] runs) {
        return Create(width, align, runs, ManagedTextShapingTestAssets.CreateFontWithPairPositioning('A', 'V', includeSpace: true));
    }

    private static byte[] Create(double width, OfficeAlignment align, PdfTextRun[] runs, byte[] font) {
        var options = new PdfCreateOptions {
            DefaultFontSize = global::OfficeIMO.OfficeLength.Points(20D), PageSetup = {
                Size = new OfficePageSize(global::OfficeIMO.OfficeLength.Points(width + 40D), global::OfficeIMO.OfficeLength.Points(250D)),
                Margins = { Left = global::OfficeIMO.OfficeLength.Points(20D), Right = global::OfficeIMO.OfficeLength.Points(20D), Top = global::OfficeIMO.OfficeLength.Points(20D), Bottom = global::OfficeIMO.OfficeLength.Points(20D) }
            },
            TextShapingMode = PdfTextShapingMode.OpenTypeLigatures
        };
        options.RegisterNamedFontFamily(new PdfEmbeddedFontFamily(ManagedTextShapingTestAssets.FamilyName, font));
        options.RegisterNamedFontFamily(new PdfEmbeddedFontFamily("OtherFace", font));
        return PdfDocument.Create(options).Paragraph(paragraph => paragraph.AddRuns(runs), alignment: align).ToBytes();
    }
}
