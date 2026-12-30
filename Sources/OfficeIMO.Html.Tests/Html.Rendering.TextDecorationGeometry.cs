using OfficeIMO.Drawing;
using OfficeIMO.Html;
using OfficeIMO.Html.Pdf;
using OfficeIMO.Pdf;
using Xunit;

namespace OfficeIMO.Tests;

public sealed partial class HtmlRenderingTests {
    [Theory]
    [InlineData("3px", "8px", 3D, 8D)]
    [InlineData(".125em", "25%", 4D, 8D)]
    [InlineData("0", "-4px", 1D, -4D)]
    public void TextDecorationLengthsPaintOnceAtTheAlphabeticOffset(string thickness, string offset, double expectedThickness, double expectedOffset) {
        string html = "<a style='font:32px/40px Arial;text-decoration:underline " + thickness
            + " solid red;text-underline-offset:" + offset + ";text-decoration-skip-ink:none' href='https://example.test'>Geometry</a>";
        HtmlRenderDocument scene = HtmlRenderTestDriver.Render(html, new HtmlRenderOptions { ViewportWidth = 600 });
        var visuals = scene.Pages.SelectMany(p => EnumerateCorpusVisuals(p.Scene)).ToArray();
        HtmlRenderText text = Assert.Single(visuals.OfType<HtmlRenderText>(), t => t.Text == "Geometry");
        HtmlRenderShape line = Assert.Single(visuals.OfType<HtmlRenderShape>(), t => t.Source?.EndsWith(":decoration:underline", StringComparison.Ordinal) == true);
        Assert.Equal(expectedThickness, line.Height, 6);
        Assert.Equal(text.Y + 32D + expectedOffset, line.Y, 6);
        Assert.Equal(text.TextAdvanceWidth!.Value, line.Width, 6);
        Assert.Equal(OfficeColor.Red, line.Shape.FillColor);
        Assert.False(text.Font.IsUnderline);
        Assert.DoesNotContain(scene.Diagnostics, d => d.Code == "HtmlRenderTextDecorationThicknessApproximated");
        PdfReadDocument pdf = PdfReadDocument.Open((HtmlConversionDocument.Parse(html).ToPdf(new HtmlPdfExportOptions { ViewportWidth = 600 })).ToBytes());
        Assert.Single(pdf.Pages.SelectMany(p => p.GetLinkAnnotations()));
        Assert.Contains("Geometry", string.Concat(pdf.Pages.Select(p => p.ExtractText())));
    }

    [Fact]
    public void NestedDecorationPropagatesColorAndGeometryThroughRelativePaintAndWrappedLines() {
        const string html = "<div style='width:85px;font:20px/24px Arial'><span style='position:relative;left:7px;top:5px;text-decoration:overline underline 3px solid red;text-underline-offset:6px;text-decoration-skip-ink:none'><span style='color:blue'>Alpha beta gamma delta</span></span></div>";
        HtmlRenderDocument scene = HtmlRenderTestDriver.Render(html, new HtmlRenderOptions { ViewportWidth = 200 });
        var visuals = scene.Pages.SelectMany(p => EnumerateCorpusVisuals(p.Scene)).ToArray();
        HtmlRenderText[] texts = visuals.OfType<HtmlRenderText>().Where(t => !string.IsNullOrWhiteSpace(t.Text)).ToArray();
        Assert.True(texts.Select(t => t.Y).Distinct().Count() > 1);
        HtmlRenderShape[] lines = visuals.OfType<HtmlRenderShape>().Where(t => t.Source?.Contains(":decoration:", StringComparison.Ordinal) == true).ToArray();
        Assert.Equal(texts.Length * 2, lines.Length);
        Assert.All(lines, line => {
            Assert.Equal(3D, line.Height);
            Assert.Equal(OfficeColor.Red, line.Shape.FillColor);
            double offset = line.Source!.EndsWith(":overline", StringComparison.Ordinal) ? -1.5D : 26D;
            Assert.Contains(texts, text => Math.Abs(text.X - line.X) < 0.000001D
                && Math.Abs(text.Y + offset - line.Y) < 0.000001D);
        });
        Assert.All(texts, text => Assert.Equal(OfficeColor.Blue, text.Color));
    }

    [Fact]
    public void CombinedSolidDecorationPreservesTextAndPaintStacking() {
        var scene = HtmlRenderTestDriver.Render("<span style='font:32px/40px Arial;text-decoration:underline overline line-through 3px solid red;text-underline-offset:8px;text-decoration-skip-ink:none'>Layer</span>", new HtmlRenderOptions());
        var visuals = scene.Pages.SelectMany(p => EnumerateCorpusVisuals(p.Scene)).ToArray();
        HtmlRenderText text = Assert.Single(visuals.OfType<HtmlRenderText>(), t => t.Text == "Layer");
        HtmlRenderShape[] lines = visuals.OfType<HtmlRenderShape>().Where(s => s.Source?.Contains(":decoration:", StringComparison.Ordinal) == true).ToArray();
        Assert.Equal(3, lines.Length);
        foreach (HtmlRenderShape line in lines) {
            bool strike = line.Source!.EndsWith(":line-through", StringComparison.Ordinal);
            Assert.Equal(strike, Array.IndexOf(visuals, line) > Array.IndexOf(visuals, text));
            if (strike) Assert.Equal(text.Y + 32D - 9.6D - 1.5D, line.Y, 6);
        }
        Assert.DoesNotContain(scene.Diagnostics, d => d.Code is "HtmlRenderTextDecorationThicknessApproximated" or "HtmlRenderTextDecorationLineUnsupported");
    }

    [Theory]
    [InlineData("solid")]
    [InlineData("double")]
    [InlineData("dashed")]
    [InlineData("dotted")]
    [InlineData("wavy")]
    public void TextDecorationPatternsExportToPdfWithoutDuplicateLinksOrText(string pattern) {
        string html = "<a href='https://example.test' style='font:32px/40px Arial;text-decoration:underline 3px "
            + pattern + " red;text-underline-offset:8px;text-decoration-skip-ink:none'>Pattern</a>";
        PdfReadDocument pdf = PdfReadDocument.Open((HtmlConversionDocument.Parse(html).ToPdf(new HtmlPdfExportOptions { ViewportWidth = 600 })).ToBytes());
        Assert.Single(pdf.Pages.SelectMany(p => p.GetLinkAnnotations()));
        Assert.Equal("Pattern", string.Concat(pdf.Pages.Select(p => p.ExtractText())).Trim());
    }

    [Theory]
    [InlineData(12D, 1D, 1D)]
    [InlineData(20D, 2D, 1D)]
    [InlineData(24D, 2D, 2D)]
    [InlineData(32D, 3D, 2D)]
    [InlineData(48D, 4D, 3D)]
    public void AutomaticUnderlineIsAsThickAndAsFarFromTheTextAsInBrowsers(double size, double thickness, double offset) {
        var scene = RenderUnderlineFixture("<p style='font-size:" + size + "px'><a href='https://example.test'>nnn</a></p>");
        HtmlRenderText text = Assert.Single(EnumerateCorpusVisuals(scene.Pages[0].Scene).OfType<HtmlRenderText>());
        HtmlRenderShape line = Assert.Single(DecorationLines(scene));
        Assert.Equal(thickness, line.Height, 6);
        Assert.Equal(text.Y + size + offset, line.Y, 6);
        Assert.Equal(5, line.Shape.PathCommands.Count);
        Assert.False(scene.HasLoss);
    }

    [Theory]
    [InlineData("", 10)]
    [InlineData("text-decoration-skip-ink:none", 5)]
    public void UnderlineLeavesRoomAroundDescenders(string declarations, int commands) {
        var scene = RenderUnderlineFixture("<p style='font-size:40px'><u style='" + declarations + "'>npn</u></p>");
        HtmlRenderText text = Assert.Single(EnumerateCorpusVisuals(scene.Pages[0].Scene).OfType<HtmlRenderText>());
        HtmlRenderShape line = Assert.Single(DecorationLines(scene));
        Assert.Equal(commands, line.Shape.PathCommands.Count);
        if (commands == 5) return;
        double gapStart = line.Shape.PathCommands[1].Point.X, gapEnd = line.Shape.PathCommands[5].Point.X;
        // The gap lies within the middle letter apart from the thickness kept free on both sides.
        double letter = text.TextAdvanceWidth!.Value / 3D;
        Assert.InRange(gapStart, letter - 4D, letter * 1.5D);
        Assert.InRange(gapEnd, letter + 8D, letter * 2D + 4D);
    }

    [Fact]
    public void LinkUnderlineStaysOnTheBaselineOfTheLinkUnderASuperscript() {
        HtmlRenderDocument inside = RenderUnderlineFixture("<p><a href='https://example.test'>note<sup>1</sup></a></p>");
        HtmlRenderText superscript = Assert.Single(inside.Pages[0].Visuals.OfType<HtmlRenderText>(), item => item.Text == "1");
        HtmlRenderShape underline = Assert.Single(DecorationLines(inside));
        Assert.Equal(superscript.X + superscript.TextAdvanceWidth!.Value, underline.X + underline.Width, 3);
        var raised = DecorationLines(RenderUnderlineFixture("<p><u>note</u><sup><a href='https://example.test'>1</a></sup></p>"));
        Assert.True(raised[1].Y < raised[0].Y - 2D);
    }

    [Fact]
    public void DeletedLinkKeepsItsOwnUnderlineAndTheLineThroughAroundIt() {
        var lines = DecorationLines(RenderUnderlineFixture("<p><del style='color:red'>a <a href='https://example.test'>nn</a></del></p>"));
        HtmlRenderShape[] link = lines.Skip(lines.Length - 2).ToArray();
        Assert.EndsWith(":underline", link[0].Source);
        Assert.Equal(OfficeColor.FromRgb(0, 0, 238), link[0].Shape.FillColor);
        Assert.EndsWith(":line-through", link[1].Source);
        Assert.Equal(OfficeColor.Red, link[1].Shape.FillColor);
    }

    [Theory]
    [InlineData("\u202Eabc\u202C")]
    [InlineData("\u05E7\u05D9\u05E9\u05D5\u05E8")]
    public void TextDecorationPaintsUnderRightToLeftText(string value) {
        var scene = HtmlRenderTestDriver.Render("<span style='text-decoration:underline 3px solid red;text-underline-offset:8px'>" + value + "</span>", new HtmlRenderOptions());
        Assert.NotEmpty(DecorationLines(scene));
        Assert.All(DecorationLines(scene), line => Assert.Equal(3D, line.Height, 6));
        Assert.DoesNotContain(scene.NativeDiagnostics, d => d.Code == "HtmlRenderTextDecorationThicknessApproximated");
    }

    [Theory]
    [InlineData("text-decoration:underline from-font", "from-font")]
    [InlineData("text-decoration-line:underline;text-decoration-thickness:FROM-FONT", "from-font")]
    [InlineData("text-decoration:overline 3px;writing-mode:vertical-rl", "vertical")]
    public void SpecializedDecorationGeometryRetainsActionableLoss(string declarations, string detail) {
        var scene = HtmlRenderTestDriver.Render("<span style='" + declarations + "'>Boundary</span>", new HtmlRenderOptions());
        Assert.Contains(scene.NativeDiagnostics, d => d.Code == "HtmlRenderTextDecorationThicknessApproximated" && d.Detail?.Contains(detail, StringComparison.Ordinal) == true);
        Assert.True(scene.HasLoss);
    }

    [Fact]
    public void OneLineRunsUnderAllWordsOfAJustifiedLink() {
        HtmlRenderDocument scene = RenderUnderlineFixture("<p style='width:300px;text-align:justify'>"
            + "<a href='https://example.test'>one two <b>three four</b> <s>five six</s> seven eight nine ten eleven twelve thirteen</a></p>");
        HtmlRenderText[] words = scene.Pages[0].Visuals.OfType<HtmlRenderText>().ToArray();
        double firstLine = words[0].LayoutY;

        HtmlRenderShape underline = Assert.Single(DecorationLines(scene), line => line.LayoutY == firstLine && line.Source!.EndsWith(":underline", StringComparison.Ordinal));
        Assert.Equal(words[0].X, underline.X, 3);
        Assert.Equal(300D, underline.Width, 1);
        // Browsers draw a line through text above the text, and an underline below it.
        HtmlRenderVisual[] order = scene.Pages[0].Visuals.ToArray();
        HtmlRenderShape through = Assert.Single(DecorationLines(scene), line => line.Source!.EndsWith(":line-through", StringComparison.Ordinal));
        Assert.True(Array.IndexOf(order, underline) < Array.IndexOf(order, words[0]));
        Assert.True(Array.IndexOf(order, through) > Array.IndexOf(order, words.Last(word => word.Text.Contains("six", StringComparison.Ordinal))));
    }

    [Fact]
    public void UnderlineOfALinkIsPaintedOverTheBackgroundOfItsGeneratedText() {
        HtmlRenderDocument scene = RenderUnderlineFixture(
            "<style>a::after{content:'nn';background:yellow;padding-bottom:8px}</style><p><a href='https://example.test'>nn</a></p>");
        HtmlRenderVisual[] order = scene.Pages[0].Visuals.ToArray();
        HtmlRenderShape background = Assert.Single(order.OfType<HtmlRenderShape>(), shape => shape.Shape.FillColor == OfficeColor.Yellow);

        HtmlRenderShape underline = Assert.Single(DecorationLines(scene), line => line.X + line.Width > background.X + 1D);
        Assert.Equal(background.X + background.Width, underline.X + underline.Width, 3);
        Assert.True(Array.IndexOf(order, underline) > Array.IndexOf(order, background));
    }

    [Fact]
    public void WavyUnderlineGoesOnThroughPartsWithAPdfTag() {
        HtmlRenderDocument scene = RenderUnderlineFixture("<p><a href='https://example.test'"
            + " style='text-decoration-style:wavy;-officeimo-pdf-tag-type:section'>nn <span>nn</span></a></p>");

        Assert.Single(DecorationLines(scene));
    }

    [Fact]
    public void VeryLongDottedUnderlineIsKeptInSeveralShapes() {
        // Each half fits the limit of one shape, about 131,000 pixels; the whole line doesn't.
        string half = new string('n', 1000);
        HtmlRenderShape[] line = DecorationLines(RenderUnderlineFixture("<p style='white-space:nowrap;letter-spacing:100px;overflow:hidden'>"
            + "<a href='https://example.test' style='text-decoration:underline dotted 1px'>" + half + "<span>" + half + "</span></a></p>"))
            .OrderBy(shape => shape.X).ToArray();

        Assert.Equal(2, line.Length);
        Assert.Equal(line[0].X + line[0].Width, line[1].X, 3);
        Assert.True(line[0].Width + line[1].Width > 200000D);
        // The first shape ends after a whole dot and space.
        Assert.Equal(0D, Math.IEEERemainder(line[0].Width, 2D), 6);
    }

    [Theory]
    [InlineData("auto", 5)]
    [InlineData("all", 10)]
    public void UnderlineLeavesRoomAroundIdeographsOnlyWhenAskedForAllGaps(string skipInk, int commands) {
        byte[] font = File.ReadAllBytes(Path.Combine(RepositoryTestPaths.Find(),
            "Sources", "OfficeIMO.TestAssets", "Fonts", "OfficeIMOBaselineSans-Regular.ttf"));
        // The ideograph gets the outline of the letter p, glyph 107, which reaches below the line.
        byte[] characters = CreateHtmlRenderFormat12Cmap(0x7530);
        characters[39] = 107;
        int record = 12;
        while (System.Text.Encoding.ASCII.GetString(font, record, 4) != "cmap") record += 16;
        characters.CopyTo(font, (int)System.Buffers.Binary.BinaryPrimitives.ReadUInt32BigEndian(font.AsSpan(record + 8)));
        var options = new HtmlRenderOptions { Mode = HtmlRenderMode.Continuous, ViewportWidth = 600D };
        options.Fonts.Add("Ideographs", font);

        HtmlRenderDocument scene = HtmlRenderTestDriver.Render(
            "<p style='font:40px Ideographs'><u style='text-decoration-skip-ink:" + skipInk + "'>\u7530\u7530</u></p>", options);

        Assert.Equal(commands, Assert.Single(DecorationLines(scene)).Shape.PathCommands.Count);
    }

    private static HtmlRenderDocument RenderUnderlineFixture(string html) {
        var options = new HtmlRenderOptions { Mode = HtmlRenderMode.Continuous, ViewportWidth = 600D };
        options.Fonts.Add("Fixture", File.ReadAllBytes(Path.Combine(RepositoryTestPaths.Find(),
            "Sources", "OfficeIMO.TestAssets", "Fonts", "OfficeIMOBaselineSans-Regular.ttf")));
        return HtmlRenderTestDriver.Render("<style>body{font:16px Fixture}</style>" + html, options);
    }
}
