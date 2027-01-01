using OfficeIMO.Drawing;
using OfficeIMO.Pdf;
using OfficeIMO.Tests.Pdf;
using System.Text;
using System.Globalization;
using System.Text.RegularExpressions;
using Xunit;

namespace OfficeIMO.Pdf.Tests;

public class PdfTextCaseTests {
    [Theory]
    [InlineData(true, true)]
    [InlineData(true, false)]
    [InlineData(false, true)]
    public void RichParagraphUnderlinesSpacesUsingTheirSourceRun(bool firstUnderlined, bool secondUnderlined) {
        byte[] bytes = PdfDocument.Create(new PdfCreateOptions { CompressContentStreams = false, DefaultFont = PdfStandardFont.Courier })
            .Paragraph(paragraph => {
                if (firstUnderlined) paragraph.AddText("Elite ").Underline();
                else paragraph.AddText("Elite ");
                if (secondUnderlined) paragraph.AddText("Performance").Underline();
                else paragraph.AddText("Performance");
            })
            .ToBytes();

        // One stroke runs under the words and the space of the underlined runs. Every Courier letter is 0.6 em wide.
        PdfTextSpan[] spans = PdfReadDocument.Open(bytes).Pages[0].GetTextSpans().ToArray();
        double left = spans.Min(span => span.X), letter = spans[0].FontSize * 0.6D;
        string raw = Encoding.ASCII.GetString(bytes);
        Match stroke = Assert.Single(Regex.Matches(raw, @"(?<start>\d+(?:\.\d+)?) (?<y>\d+(?:\.\d+)?) m (?<end>\d+(?:\.\d+)?) \k<y> l S").Cast<Match>());
        Assert.Equal(left + (firstUnderlined ? 0 : 6) * letter, double.Parse(stroke.Groups["start"].Value, CultureInfo.InvariantCulture), 1);
        Assert.Equal(left + (secondUnderlined ? 17 : 6) * letter, double.Parse(stroke.Groups["end"].Value, CultureInfo.InvariantCulture), 1);
    }

    [Fact]
    public void RichParagraphWordsUnderlineLeavesSpacesClear() {
        byte[] bytes = PdfDocument.Create(new PdfCreateOptions { CompressContentStreams = false })
            .Paragraph(paragraph => paragraph.AddText("Elite Performance").UnderlineStyle(OfficeTextDecorationStyle.Words))
            .ToBytes();
        MatchCollection strokes = Regex.Matches(Encoding.ASCII.GetString(bytes), @"(?<start>\d+(?:\.\d+)?) (?<y>\d+(?:\.\d+)?) m (?<end>\d+(?:\.\d+)?) \k<y> l S");
        Assert.Equal(2, strokes.Count);
        double firstEnd = double.Parse(strokes[0].Groups["end"].Value, CultureInfo.InvariantCulture);
        double secondStart = double.Parse(strokes[1].Groups["start"].Value, CultureInfo.InvariantCulture);
        Assert.True(secondStart - firstEnd > 1);
    }

    [Theory]
    [InlineData(OfficeTextBaseline.Superscript)]
    [InlineData(OfficeTextBaseline.Subscript)]
    public void UnderlinedScriptSpaceUsesTheSourceRunBaseline(OfficeTextBaseline baseline) {
        byte[] bytes = PdfDocument.Create(new PdfCreateOptions { CompressContentStreams = false, DefaultFont = PdfStandardFont.Courier })
            .Paragraph(paragraph => paragraph.AddRuns(new[] {
                new PdfTextRun("Elite ", underlineStyle: OfficeTextDecorationStyle.Single, baseline: baseline, fontSize: global::OfficeIMO.OfficeLength.Points(18)),
                new PdfTextRun("Performance", fontSize: global::OfficeIMO.OfficeLength.Points(18))
            }))
            .ToBytes();

        MatchCollection strokes = Regex.Matches(Encoding.ASCII.GetString(bytes), @"(?<start>\d+(?:\.\d+)?) (?<y>\d+(?:\.\d+)?) m (?<end>\d+(?:\.\d+)?) \k<y> l S");
        // The word and its space share one stroke only when both sit on the run's baseline.
        Match stroke = Assert.Single(strokes.Cast<Match>());
        double length = double.Parse(stroke.Groups["end"].Value, CultureInfo.InvariantCulture) - double.Parse(stroke.Groups["start"].Value, CultureInfo.InvariantCulture);
        Assert.Equal(6 * 0.6D * PdfReadDocument.Open(bytes).Pages[0].GetTextSpans().Min(span => span.FontSize), length, 1);
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void DrawingWordsUnderlineLeavesSpacesClear(bool wrapText) {
        var drawing = new OfficeDrawing(240, 45).AddStyledText(
            "Elite Performance", 5, 4, 220, 34, new OfficeFontInfo("Arial", 15), OfficeColor.Black,
            OfficeAlignment.Left, null, OfficeTextVerticalAlignment.Top, 0, null, null,
            wrapText, false, false, false, false, null, null,
            OfficeTextDecorationStyle.Words, OfficeTextDecorationStyle.None, OfficeTextBaseline.Normal);
        byte[] bytes = PdfDocument.Create(new PdfCreateOptions { CompressContentStreams = false })
            .Canvas(canvas => canvas.Drawing(drawing, global::OfficeIMO.OfficeLength.Points(10), global::OfficeIMO.OfficeLength.Points(10), global::OfficeIMO.OfficeLength.Points(240), global::OfficeIMO.OfficeLength.Points(45)))
            .ToBytes();

        MatchCollection strokes = Regex.Matches(Encoding.ASCII.GetString(bytes), @"(?<start>\d+(?:\.\d+)?) (?<y>\d+(?:\.\d+)?) m (?<end>\d+(?:\.\d+)?) \k<y> l S");
        Assert.Equal(2, strokes.Count);
        double firstEnd = double.Parse(strokes[0].Groups["end"].Value, CultureInfo.InvariantCulture);
        double secondStart = double.Parse(strokes[1].Groups["start"].Value, CultureInfo.InvariantCulture);
        Assert.True(secondStart - firstEnd > 1);
    }

    [Fact]
    public void ShapedRightToLeftWordsUnderlineFollowsVisualWordOrder() {
        string? fontPath = PdfComplianceTestFonts.FindLocalTrueTypeFont();
        if (fontPath == null) return;
        const string text = "שלום ים";
        byte[] fontData = File.ReadAllBytes(fontPath);
        PdfTrueTypeFontProgram font = PdfTrueTypeFontProgram.Parse(fontData, "RTL underline test");
        if (PdfTextDiagnostics.AnalyzeEmbeddedFontText(text, font).Count > 0) return;

        var drawing = new OfficeDrawing(240, 45).AddStyledText(
            text, 5, 4, 220, 34, new OfficeFontInfo("Arial", 18), OfficeColor.Black,
            OfficeAlignment.Left, null, OfficeTextVerticalAlignment.Top, 0, null, null,
            false, false, false, false, false, null, null,
            OfficeTextDecorationStyle.Words, OfficeTextDecorationStyle.None, OfficeTextBaseline.Normal);
        byte[] bytes = PdfDocument.Create(new PdfCreateOptions { CompressContentStreams = false }
                .EmbedStandardFont(PdfStandardFont.Helvetica, fontData, "RTL underline test")
                .TextShapingProvider(OfficeManagedTextShapingProvider.Instance))
            .Canvas(canvas => canvas.Drawing(drawing, global::OfficeIMO.OfficeLength.Points(10), global::OfficeIMO.OfficeLength.Points(10), global::OfficeIMO.OfficeLength.Points(240), global::OfficeIMO.OfficeLength.Points(45)))
            .ToBytes();

        MatchCollection strokes = Regex.Matches(Encoding.ASCII.GetString(bytes), @"(?<start>\d+(?:\.\d+)?) (?<y>\d+(?:\.\d+)?) m (?<end>\d+(?:\.\d+)?) \k<y> l S");
        Assert.Equal(2, strokes.Count);
        double firstStart = double.Parse(strokes[0].Groups["start"].Value, CultureInfo.InvariantCulture);
        double firstEnd = double.Parse(strokes[0].Groups["end"].Value, CultureInfo.InvariantCulture);
        double secondStart = double.Parse(strokes[1].Groups["start"].Value, CultureInfo.InvariantCulture);
        double secondEnd = double.Parse(strokes[1].Groups["end"].Value, CultureInfo.InvariantCulture);
        Assert.True(firstEnd - firstStart < secondEnd - secondStart);
        Assert.True(secondStart - firstEnd > 1);
    }

    [Fact]
    public void HeaderWordsUnderlineLeavesSpacesClear() {
        byte[] bytes = PdfDocument.Create(new PdfCreateOptions { CompressContentStreams = false })
            .Header(header => header.Text(text => text.Run(new PdfTextRun("Elite Performance", underlineStyle: OfficeTextDecorationStyle.Words))))
            .Paragraph(paragraph => paragraph.AddText("Body"))
            .ToBytes();
        MatchCollection strokes = Regex.Matches(Encoding.ASCII.GetString(bytes), @"(?<start>\d+(?:\.\d+)?) (?<y>\d+(?:\.\d+)?) m (?<end>\d+(?:\.\d+)?) \k<y> l S");
        Assert.Equal(2, strokes.Count);
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void HeaderAndWatermarkNewlinesStopAtTheLayoutLineLimit(bool watermark) {
        string text = new string('\n', 100_001);
        PdfDocument document = (watermark
                ? PdfDocument.Create().Watermark(PdfTestWatermarks.Text("x" + text))
                : PdfDocument.Create(new PdfCreateOptions { PageSetup = { Header = { Show = true, Format = text } } }))
            .Paragraph(paragraph => paragraph.AddText("Body"));

        var error = Assert.Throws<System.IO.InvalidDataException>(() => document.ToBytes());
        Assert.Contains("100,000", error.Message);
    }

    [Fact]
    public void WithTextCasePreservesImmutableRunFormatting() {
        PdfTextRun source = new("Styled", bold: true,
            color: global::OfficeIMO.OfficeColor.FromRgb(51, 102, 153), italic: true,
            fontSize: global::OfficeIMO.OfficeLength.Points(14), baseline: OfficeTextBaseline.Superscript,
            backgroundColor: global::OfficeIMO.OfficeColor.FromRgb(240, 240, 240), fontFamily: "Aptos",
            underlineStyle: OfficeTextDecorationStyle.Dashed,
            strikethroughStyle: OfficeTextDecorationStyle.Double,
            decorationColor: global::OfficeIMO.OfficeColor.FromRgb(200, 10, 20));

        PdfTextRun actual = source.WithTextCase(OfficeTextCase.ToggleCase);

        Assert.Equal("sTYLED", actual.Text);
        Assert.True(actual.Bold);
        Assert.True(actual.Italic);
        Assert.True(actual.Underline);
        Assert.True(actual.Strikethrough);
        Assert.Equal(OfficeTextBaseline.Superscript, actual.Baseline);
        Assert.Equal(14D, (actual.FontSize?.ToPoints()));
        Assert.Equal("Aptos", actual.FontFamily);
        Assert.Equal(source.Color, actual.Color);
        Assert.Equal(source.BackgroundColor, actual.BackgroundColor);
        Assert.Equal(OfficeTextDecorationStyle.Dashed, actual.UnderlineStyle);
        Assert.Equal(OfficeTextDecorationStyle.Double, actual.StrikethroughStyle);
        Assert.Equal(source.DecorationColor, actual.DecorationColor);
    }

    [Fact]
    public void PdfWriterEmitsNativeDecorationPatterns() {
        PdfTextRun run = new(
            "Decorated",
            color: global::OfficeIMO.OfficeColor.FromRgb(10, 20, 30),
            underlineStyle: OfficeTextDecorationStyle.Dashed,
            strikethroughStyle: OfficeTextDecorationStyle.Double,
            decorationColor: global::OfficeIMO.OfficeColor.FromRgb(255, 0, 0));

        byte[] bytes = PdfDocument.Create(new PdfCreateOptions { CompressContentStreams = false })
            .Header(header => header.Text(text => text.Run(run)))
            .Paragraph(paragraph => paragraph.AddText("Body").UnderlineStyle(OfficeTextDecorationStyle.Dashed).StrikethroughStyle(OfficeTextDecorationStyle.Double))
            .ToBytes();

        string raw = Encoding.ASCII.GetString(bytes);
        Assert.Contains("] 0 d", raw, System.StringComparison.Ordinal);
        Assert.Contains("1 0 0 RG", raw, System.StringComparison.Ordinal);
        Assert.True(raw.Split(new[] { " l S" }, System.StringSplitOptions.None).Length >= 4,
            "Expected one dashed underline plus two lines for the double strikethrough.");
    }

    [Fact]
    public void PdfTextRejectsUndefinedDecorationStyles() {
        Assert.Throws<System.ArgumentOutOfRangeException>(() => new PdfTextRun(
            "Invalid",
            underlineStyle: (OfficeTextDecorationStyle)99));
        Assert.Throws<System.ArgumentOutOfRangeException>(() => new PdfTextRun(
            "Invalid",
            strikethroughStyle: (OfficeTextDecorationStyle)99));
    }

    [Fact]
    public void PdfWriterRendersSharedDrawingRichTextWithStylesAndFrameLayout() {
        var drawing = new OfficeDrawing(220D, 90D)
            .AddRichText(
                new[] {
                    new OfficeRichTextRun(
                        "Styled ", OfficeLength.Points(16D), OfficeColor.DarkBlue,
                        bold: true, italic: true,
                        underlineStyle: OfficeTextDecorationStyle.Dashed),
                    new OfficeRichTextRun(
                        "H2O", OfficeLength.Points(16D), OfficeColor.DarkRed,
                        strikethroughStyle: OfficeTextDecorationStyle.Double,
                        baseline: OfficeTextBaseline.Subscript)
                },
                10D, 10D, 200D, 70D,
                alignment: OfficeAlignment.Center,
                verticalAlignment: OfficeTextVerticalAlignment.Center,
                rotationDegrees: 4D,
                wrapText: true,
                shrinkToFit: true,
                padding: new OfficeTextPadding(4D, 4D, 4D, 4D),
                paragraphIndent: OfficeTextParagraphIndent.FirstLine(6D));

        byte[] bytes = PdfDocument.Create(new PdfCreateOptions { CompressContentStreams = false })
            .Drawing(drawing)
            .ToBytes();

        string raw = Encoding.ASCII.GetString(bytes);
        Assert.Contains(" cm", raw, System.StringComparison.Ordinal);
        Assert.Contains("] 0 d", raw, System.StringComparison.Ordinal);
        using var parsed = UglyToad.PdfPig.PdfDocument.Open(bytes);
        var letters = parsed.GetPage(1).Letters;
        var normal = letters.Single(letter => letter.Value == "S");
        var subscript = letters.Single(letter => letter.Value == "H");
        Assert.True(subscript.StartBaseLine.Y < normal.StartBaseLine.Y);
        Assert.True(subscript.FontSize < normal.FontSize);
        Assert.True(raw.Split(new[] { " l S" }, System.StringSplitOptions.None).Length >= 4,
            "Expected a dashed underline and both lines of a double strikethrough.");
    }
}
