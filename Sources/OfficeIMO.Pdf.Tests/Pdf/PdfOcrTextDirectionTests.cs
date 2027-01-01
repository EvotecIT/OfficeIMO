using OfficeIMO.Ocr;
using OfficeIMO.Pdf;
using OfficeIMO.Pdf.Ocr;
using Xunit;

namespace OfficeIMO.Tests.Pdf;

/// <summary>Providers report upright boxes in their reading order; the direction of the text follows from both.</summary>
public sealed class PdfOcrTextDirectionTests {
    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public async Task ReadsColumnsOfVerticalWritingFromRightToLeft(bool hasLines) {
        string[][] columns = { new[] { "すべての", "人", "間は、" }, new[] { "生まれ", "ながら" }, new[] { "自由で", "ある。" } };
        var spans = new List<OcrTextSpan>();
        for (int column = 0; column < columns.Length; column++) {
            double y = 0.1D;
            foreach (string text in columns[column]) {
                spans.Add(Word(text, 0.6D - column * 0.05D, y, 0.03D, 0.03D * text.Length, hasLines ? column : null));
                y += 0.03D * text.Length;
            }
        }
        if (!hasLines) spans.Reverse();

        PdfSearchableOcrResult result = await Recognize(spans);

        const string expected = "すべての人間は、生まれながら自由である。";
        Assert.Equal(expected, WithoutSpaces(result.Ocr.Text));
        PdfRecognizedWord word = result.Ocr.Pages[0].Words.Single(static item => item.Text == "すべての");
        Assert.Equal(word.Geometry.BottomLeft.X, word.Geometry.BottomRight.X, 6);
        Assert.True(word.Geometry.BottomRight.Y > word.Geometry.BottomLeft.Y);
        Assert.Equal(expected, WithoutSpaces(Structured(result)));
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public async Task ReadsLinesAtAQuarterTurnInTheOrderOfTheProvider(bool runsUp) {
        string[][] lines = { new[] { "Measured", "values", "of" }, new[] { "the", "second", "sample" } };
        var spans = new List<OcrTextSpan>();
        for (int line = 0; line < lines.Length; line++) {
            double y = 0.1D;
            foreach (string text in lines[line]) {
                double height = 0.012D * text.Length;
                spans.Add(Word(text, runsUp ? 0.3D + line * 0.04D : 0.6D - line * 0.04D, runsUp ? 1D - y - height : y, 0.03D, height, line));
                y += height + 0.012D;
            }
        }

        PdfSearchableOcrResult result = await Recognize(spans);

        const string expected = "Measured values of the second sample";
        Assert.Equal(expected, Normalize(result.Ocr.Text));
        Assert.Equal(expected, Normalize(Structured(result)));
    }

    [Theory]
    [InlineData(0.44D, true)]
    [InlineData(0.1D, false)]
    public async Task ASingleWordTurnsOnlyWithALineBesideIt(double x, bool turns) {
        PdfSearchableOcrResult result = await Recognize(new[] { Word("Turned", 0.5D, 0.1D, 0.03D, 0.18D, 1), Word("text", 0.5D, 0.3D, 0.03D, 0.12D, 1), Word("ill", x, 0.1D, 0.03D, 0.07D, 2) });

        PdfSelectionQuad word = result.Ocr.Pages[0].Words.Single(static item => item.Text == "ill").Geometry;
        Assert.Equal(turns, Math.Abs(word.BottomLeft.X - word.BottomRight.X) < 0.001D);
    }

    [Fact]
    public async Task StackedWordsOfOneProviderLineStayUpright() {
        PdfSearchableOcrResult result = await Recognize(new[] { Word("Total", 0.2D, 0.1D, 0.08D, 0.02D, 1), Word("amount", 0.2D, 0.13D, 0.1D, 0.02D, 1) });

        Assert.Equal(new[] { "Total", "amount" }, result.Ocr.Pages[0].Words.Select(static word => word.Text));
        Assert.All(result.Ocr.Pages[0].Words, static word => Assert.Equal(word.Geometry.BottomLeft.Y, word.Geometry.BottomRight.Y, 6));
    }

    [Fact]
    public async Task ShortWordsGoOnWithTheColumnOfTheirBlock() {
        OcrTextSpan[] spans = {
            Word("間", 0.5D, 0.22D, 0.03D, 0.03D), Word("人", 0.5D, 0.18D, 0.03D, 0.03D), Word("東京", 0.5D, 0.1D, 0.03D, 0.07D), Word("大阪の町", 0.45D, 0.1D, 0.03D, 0.14D),
            Word("OK", 0.45D, 0.25D, 0.03D, 0.02D)
        };
        // Not every word has to name its block.
        foreach (OcrTextSpan span in spans) span.BlockId = span.Text == "OK" ? "2" : span.Text == "人" ? null : "1";

        PdfSearchableOcrResult result = await Recognize(spans);

        Assert.Equal("東京人間大阪の町OK", WithoutSpaces(result.Ocr.Text));
        PdfRecognizedWord other = result.Ocr.Pages[0].Words.Single(static word => word.Text == "OK");
        Assert.Equal(other.Geometry.BottomLeft.Y, other.Geometry.BottomRight.Y, 6);
    }

    [Fact]
    public async Task DirectionOfAnotherBlockLeavesALineAsItIs() {
        OcrTextSpan[] spans = {
            Word("See", 0.1D, 0.1D, 0.08D, 0.04D), Word("שלום", 0.2D, 0.1D, 0.08D, 0.04D), Word("here", 0.3D, 0.1D, 0.08D, 0.04D), Word("פסקהארוכהבעברית", 0.1D, 0.3D, 0.3D, 0.02D)
        };
        foreach (OcrTextSpan span in spans) span.BlockId = span.Text.Length > 10 ? "2" : "1";

        Assert.Contains("See שלום here", (await Recognize(spans)).Ocr.Text);
    }

    [Fact]
    public async Task KeepsLeftToRightWordsOfARightToLeftLineInOrder() {
        // "התקן ISO 9001 חל" and "ISO 9001 תקן" as the page shows them, and a date, without lines or an order of the provider.
        OcrTextSpan[] spans = {
            Word("חל", 0.2D, 0.1D, 0.04D, 0.02D), Word("ISO", 0.25D, 0.1D, 0.06D, 0.02D), Word("9001", 0.32D, 0.1D, 0.08D, 0.02D), Word("התקן", 0.41D, 0.1D, 0.09D, 0.02D),
            Word("ISO", 0.27D, 0.14D, 0.06D, 0.02D), Word("9001", 0.34D, 0.14D, 0.08D, 0.02D), Word("תקן", 0.43D, 0.14D, 0.07D, 0.02D),
            Word("2026", 0.3D, 0.18D, 0.08D, 0.02D), Word("15,", 0.39D, 0.18D, 0.04D, 0.02D), Word("יום", 0.44D, 0.18D, 0.06D, 0.02D)
        };

        PdfSearchableOcrResult result = await Recognize(spans);

        Assert.Equal("התקן ISO 9001 חל תקן ISO 9001 יום 15, 2026", Normalize(result.Ocr.Text));
    }

    private static Task<PdfSearchableOcrResult> Recognize(IReadOnlyList<OcrTextSpan> spans) {
        for (int index = 0; index < spans.Count; index++) spans[index].Sequence = index;
        var provider = new DelegateOcrEngine("directions", (_, _) => Task.FromResult(new OcrResult { Spans = spans }));
        byte[] source = PdfDocument.Create().Image(PdfPngTestImages.CreateRgbPng(245, 245, 245), 200, 100).ToBytes();
        return PdfDocument.Load(source).MakeSearchableAsync(provider, new PdfOcrMergeOptions { Dpi = 72 });
    }

    private static OcrTextSpan Word(string text, double x, double y, double width, double height, int? line = null) => new OcrTextSpan {
        Text = text, Level = OcrTextSpanLevel.Word, Confidence = 1D, LineId = line?.ToString(),
        CoordinateUnit = OcrCoordinateUnit.Normalized, Region = new OcrRegion { X = x, Y = y, Width = width, Height = height }
    };

    private static string Structured(PdfSearchableOcrResult result) =>
        PdfDocument.Load(result.Document.ToBytes()).Read(new PdfLoadOptions { Profile = PdfReadProfile.Structured }).Text;

    private static string Normalize(string value) => System.Text.RegularExpressions.Regex.Replace(value, @"\s+", " ").Trim();

    private static string WithoutSpaces(string value) => System.Text.RegularExpressions.Regex.Replace(value, @"\s+", string.Empty);
}
