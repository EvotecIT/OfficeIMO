using System.Globalization;
using System.Reflection;
using System.Text;
using System.Text.RegularExpressions;
using Xunit;

namespace OfficeIMO.Drawing.Tests;

public sealed class OfficeRichTextFormattingTests {
    [Fact]
    public void PreTypographyConstructorsRemainBinaryDiscoverable() {
        ConstructorInfo? run = typeof(OfficeRichTextRun).GetConstructor(new[] {
            typeof(string), typeof(OfficeLength), typeof(OfficeColor), typeof(bool), typeof(bool),
            typeof(bool), typeof(string), typeof(bool), typeof(OfficeColor?)
        });
        ConstructorInfo? segment = typeof(OfficeRichTextSegment).GetConstructor(new[] {
            typeof(string), typeof(double), typeof(double), typeof(OfficeColor), typeof(bool),
            typeof(bool), typeof(bool), typeof(string), typeof(bool), typeof(OfficeColor?)
        });

        Assert.NotNull(run);
        Assert.NotNull(segment);
    }

    [Fact]
    public void PreTypographyRendererMethodsRemainBinaryDiscoverable() {
        Assert.NotNull(typeof(OfficeRasterCanvas).GetMethod(nameof(OfficeRasterCanvas.DrawTextLine), new[] {
            typeof(string), typeof(double), typeof(double), typeof(double), typeof(OfficeColor),
            typeof(bool), typeof(bool), typeof(OfficeAlignment), typeof(double), typeof(double), typeof(double),
            typeof(bool), typeof(bool), typeof(string), typeof(bool), typeof(bool)
        }));
        AssertMethod(nameof(OfficeTextBlockRenderer.DrawRasterTextBlock),
            typeof(OfficeRasterCanvas), typeof(OfficeTextBlockLayout),
            typeof(double), typeof(double), typeof(double), typeof(double), typeof(OfficeColor),
            typeof(OfficeAlignment), typeof(OfficeTextVerticalAlignment),
            typeof(bool), typeof(bool), typeof(bool),
            typeof(double), typeof(double), typeof(double), typeof(bool), typeof(double), typeof(bool), typeof(string),
            typeof(bool), typeof(bool));
        AssertMethod(nameof(OfficeTextBlockRenderer.DrawRasterTextBox),
            typeof(OfficeRasterCanvas), typeof(OfficeTextBlockRenderPlan), typeof(OfficeColor),
            typeof(bool), typeof(bool), typeof(bool), typeof(OfficeAlignment?), typeof(OfficeTextVerticalAlignment?),
            typeof(double), typeof(double), typeof(double), typeof(OfficeColor?), typeof(double), typeof(double),
            typeof(bool), typeof(double), typeof(bool), typeof(string));
        AssertMethod(nameof(OfficeTextBlockRenderer.AppendSvgTextElement),
            typeof(StringBuilder), typeof(string), typeof(double), typeof(double), typeof(double), typeof(OfficeColor),
            typeof(string), typeof(double), typeof(OfficeAlignment), typeof(bool), typeof(bool), typeof(bool),
            typeof(double), typeof(double), typeof(double), typeof(bool));
        AssertMethod(nameof(OfficeTextBlockRenderer.WriteSvgTextBlock),
            typeof(System.Xml.XmlWriter), typeof(OfficeTextBlockLayout),
            typeof(double), typeof(double), typeof(double), typeof(double), typeof(OfficeColor), typeof(string),
            typeof(OfficeAlignment), typeof(OfficeTextVerticalAlignment), typeof(bool), typeof(bool), typeof(bool),
            typeof(double), typeof(double), typeof(double), typeof(string), typeof(Action<System.Xml.XmlWriter>), typeof(bool));
        AssertMethod(nameof(OfficeTextBlockRenderer.WriteSvgTextBox),
            typeof(System.Xml.XmlWriter), typeof(OfficeTextBlockRenderPlan), typeof(OfficeColor), typeof(string),
            typeof(bool), typeof(bool), typeof(bool), typeof(double), typeof(double), typeof(double), typeof(string),
            typeof(OfficeColor?), typeof(double), typeof(double),
            typeof(Action<System.Xml.XmlWriter>), typeof(Action<System.Xml.XmlWriter>), typeof(bool));
    }

    [Fact]
    public void RichTextRunKeepsCompatibilityBooleansAndCanonicalStyles() {
        var run = new OfficeRichTextRun(
            "Styled",
            OfficeLength.Points(20D),
            OfficeColor.Blue,
            underlineStyle: OfficeTextDecorationStyle.Dotted,
            strikethroughStyle: OfficeTextDecorationStyle.Double,
            baseline: OfficeTextBaseline.Superscript);

        Assert.True(run.Underline);
        Assert.True(run.Strikethrough);
        Assert.Equal(OfficeTextDecorationStyle.Dotted, run.UnderlineStyle);
        Assert.Equal(OfficeTextDecorationStyle.Double, run.StrikethroughStyle);
        Assert.Equal(OfficeTextBaseline.Superscript, run.Baseline);
        Assert.Equal(13D, run.EffectiveFontSize.ToPoints());

        OfficeRichTextRun copy = run.WithTextCase(OfficeTextCase.ToggleCase);
        Assert.Equal("sTYLED", copy.Text);
        Assert.Equal(run.UnderlineStyle, copy.UnderlineStyle);
        Assert.Equal(run.StrikethroughStyle, copy.StrikethroughStyle);
        Assert.Equal(run.Baseline, copy.Baseline);
    }

    [Fact]
    public void LayoutMeasuresScriptRunsAtTheirRenderedSize() {
        var runs = new[] {
            new OfficeRichTextRun("A", OfficeLength.Points(20D), OfficeColor.Black),
            new OfficeRichTextRun("2", OfficeLength.Points(20D), OfficeColor.Black, baseline: OfficeTextBaseline.Subscript)
        };

        OfficeRichTextBlockLayout layout = OfficeTextLayoutEngine.LayoutRichTextBlock(
            runs,
            maxWidth: 100D,
            maxHeight: 40D,
            lineHeightFactor: 1.2D,
            measure: static (text, size, _) => (text?.Length ?? 0) * size,
            wrap: false);

        OfficeRichTextLine line = Assert.Single(layout.Lines);
        Assert.Equal(33D, line.Width);
        Assert.Equal(13D, line.Segments[1].Width);
        Assert.Equal(OfficeTextBaseline.Subscript, line.Segments[1].Baseline);
    }

    [Fact]
    public void ScriptOnlyLinesUseTheirEffectiveRenderedHeight() {
        OfficeRichTextBlockLayout layout = OfficeTextLayoutEngine.LayoutRichTextBlock(
            new[] { new OfficeRichTextRun("2", OfficeLength.Points(20D), OfficeColor.Black, baseline: OfficeTextBaseline.Superscript) },
            maxWidth: 100D,
            maxHeight: 13D,
            lineHeightFactor: 1D,
            measure: static (text, size, _) => (text?.Length ?? 0) * size,
            wrap: false);

        OfficeRichTextLine line = Assert.Single(layout.Lines);
        Assert.Equal(13D, line.LineHeight);
        Assert.Equal(13D, layout.LineHeight);
        Assert.Equal(13D, layout.Height);
        Assert.False(layout.Clipped);
    }

    [Fact]
    public void ScriptLineBaselinesStayInsideTheirMeasuredLineBoxes() {
        OfficeRichTextBlockLayout layout = OfficeTextLayoutEngine.LayoutRichTextBlock(
            new[] {
                new OfficeRichTextRun("H", OfficeLength.Points(20D), OfficeColor.Black),
                new OfficeRichTextRun("\n2", OfficeLength.Points(20D), OfficeColor.Black, baseline: OfficeTextBaseline.Subscript)
            },
            maxWidth: 100D,
            maxHeight: 33D,
            lineHeightFactor: 1D,
            measure: static (text, size, _) => (text?.Length ?? 0) * size,
            wrap: false);
        var svg = new StringBuilder();

        svg.AppendSvgRichTextBlock(layout, 0D, 0D, 100D, 33D, centerLineInLineHeight: true);

        Assert.Equal(33D, layout.Height);
        Assert.Equal(13D, layout.Lines[1].LineHeight);
        MatchCollection baselines = Regex.Matches(svg.ToString(), "<text[^>]* y=\\\"([^\\\"]+)\\\"");
        Assert.Equal(2, baselines.Count);
        Assert.Equal(30.92D, double.Parse(baselines[1].Groups[1].Value, CultureInfo.InvariantCulture), 6);
    }

    [Fact]
    public void MixedNormalAndSubscriptRunsExpandTheSharedVerticalExtent() {
        OfficeRichTextBlockLayout layout = OfficeTextLayoutEngine.LayoutRichTextBlock(
            new[] {
                new OfficeRichTextRun("H", OfficeLength.Points(20D), OfficeColor.Black),
                new OfficeRichTextRun("2", OfficeLength.Points(20D), OfficeColor.Black, baseline: OfficeTextBaseline.Subscript)
            },
            maxWidth: 100D,
            maxHeight: 22D,
            lineHeightFactor: 1D,
            measure: static (text, size, _) => (text?.Length ?? 0) * size,
            wrap: false);

        OfficeRichTextLine line = Assert.Single(layout.Lines);
        Assert.Equal(22D, line.LineHeight);
        Assert.Equal(22D, layout.LineHeight);
        Assert.Equal(22D, layout.Height);
    }

    [Fact]
    public void ScriptEllipsisUsesTheRenderedFontSizeWhenNoSourceTextFits() {
        OfficeRichTextBlockLayout layout = OfficeTextLayoutEngine.LayoutRichTextBlock(
            new[] { new OfficeRichTextRun("WWWW", OfficeLength.Points(10D), OfficeColor.Black, baseline: OfficeTextBaseline.Superscript) },
            maxWidth: 19.5D,
            maxHeight: 20D,
            lineHeightFactor: 1D,
            measure: static (text, size, _) => (text?.Length ?? 0) * size,
            wrap: false);

        OfficeRichTextSegment segment = Assert.Single(Assert.Single(layout.Lines).Segments);
        Assert.Equal("...", segment.Text);
        Assert.Equal(19.5D, segment.Width);
        Assert.Equal(OfficeTextBaseline.Superscript, segment.Baseline);
    }

    [Fact]
    public void SvgPreservesDecorationPatternAndScriptPlacement() {
        var segment = new OfficeRichTextSegment(
            "H2O",
            width: 20D,
            fontSize: 20D,
            color: OfficeColor.FromRgb(12, 34, 56),
            bold: true,
            italic: true,
            underline: false,
            fontFamily: "Aptos",
            underlineStyle: OfficeTextDecorationStyle.Wavy,
            baseline: OfficeTextBaseline.Subscript);
        var builder = new StringBuilder();

        builder.AppendSvgRichTextSegment(segment, 5D, 30D);

        string svg = builder.ToString();
        Assert.Contains("y=\"33\"", svg, StringComparison.Ordinal);
        Assert.Contains("font-size=\"13\"", svg, StringComparison.Ordinal);
        Assert.Contains("text-decoration=\"underline\"", svg, StringComparison.Ordinal);
        Assert.Contains("text-decoration-style=\"wavy\"", svg, StringComparison.Ordinal);
        Assert.Contains("font-weight=\"700\"", svg, StringComparison.Ordinal);
        Assert.Contains("font-style=\"italic\"", svg, StringComparison.Ordinal);
    }

    [Fact]
    public void SvgKeepsIndependentUnderlineAndStrikethroughPatterns() {
        var layout = new OfficeTextBlockLayout(
            new[] { new OfficeTextLine("Styled", 60D) },
            fontSize: 16D,
            lineHeight: 20D,
            width: 60D,
            height: 20D);
        var builder = new StringBuilder();

        builder.AppendSvgStyledTextBlock(
            layout, 0D, 0D, 100D, 30D, OfficeColor.Black,
            "Aptos", OfficeAlignment.Left, OfficeTextVerticalAlignment.Top,
            bold: false, italic: false, underline: true,
            rotationDegrees: 0D,
            rotationCenterX: 0D,
            rotationCenterY: 0D,
            centerLineInLineHeight: true,
            underlineStyle: OfficeTextDecorationStyle.Double,
            strikethrough: true,
            strikethroughStyle: OfficeTextDecorationStyle.Dotted,
            baseline: OfficeTextBaseline.Normal);

        string svg = builder.ToString();
        Assert.Contains("text-decoration=\"line-through\"", svg, StringComparison.Ordinal);
        Assert.Contains("text-decoration-style=\"dotted\"", svg, StringComparison.Ordinal);
        Assert.Contains("<tspan text-decoration=\"underline\" text-decoration-style=\"double\"", svg, StringComparison.Ordinal);
    }

    [Fact]
    public void BaselineTextBlockLayoutsUseTheRenderedFontSize() {
        var drawing = new OfficeDrawing(80D, 30D)
            .AddStyledText(
                "123456", 0D, 0D, 40D, 24D,
                new OfficeFontInfo("Aptos", 20D, OfficeFontStyle.Regular), OfficeColor.Black,
                OfficeAlignment.Left, null, OfficeTextVerticalAlignment.Top,
                0D, null, null,
                true, false, false, false, false,
                null, null,
                OfficeTextDecorationStyle.None, OfficeTextDecorationStyle.None,
                OfficeTextBaseline.Superscript);

        string svg = OfficeDrawingSvgExporter.ToSvg(drawing);
        OfficeRasterImage raster = OfficeDrawingRasterRenderer.Render(drawing);

        Assert.Contains("font-size=\"13\"", svg, StringComparison.Ordinal);
        Assert.DoesNotContain("font-size=\"8.45\"", svg, StringComparison.Ordinal);
        Assert.True(CountPaintedPixels(raster) > 0);
    }

    [Fact]
    public void RasterDistinguishesSingleAndDoubleDecorations() {
        OfficeRasterImage single = RenderDecoration(OfficeTextDecorationStyle.Single);
        OfficeRasterImage doubled = RenderDecoration(OfficeTextDecorationStyle.Double);

        int singlePixels = CountPaintedPixels(single);
        int doublePixels = CountPaintedPixels(doubled);
        Assert.True(singlePixels > 0);
        Assert.True(doublePixels > singlePixels, $"Expected a double underline to paint more pixels than a single underline ({doublePixels} <= {singlePixels}).");
    }

    [Theory]
    [InlineData(false, false)]
    [InlineData(false, true)]
    [InlineData(true, false)]
    [InlineData(true, true)]
    public void RasterRendererPreservesTypedSingleDecorationOnPlainText(bool positioned, bool strikethrough) {
        OfficeDrawing decorated = CreatePlainTextDrawing(positioned, strikethrough);
        OfficeDrawing undecorated = CreatePlainTextDrawing(positioned, null);

        OfficeRasterImage decoratedRaster = OfficeDrawingRasterRenderer.Render(decorated);
        OfficeRasterImage undecoratedRaster = OfficeDrawingRasterRenderer.Render(undecorated);

        Assert.False(decoratedRaster.GetPixels().SequenceEqual(undecoratedRaster.GetPixels()));
        Assert.True(CountPaintedPixels(decoratedRaster) > 0);
    }

    [Fact]
    public void RasterWavyDecorationDoesNotCollapseToASingleLine() {
        byte[] single = RenderDecoration(OfficeTextDecorationStyle.Single).GetPixels();
        byte[] wavy = RenderDecoration(OfficeTextDecorationStyle.Wavy).GetPixels();

        Assert.False(single.SequenceEqual(wavy));
        Assert.True(CountPaintedRows(wavy, width: 180, minimumY: 27) >= 3);
    }

    [Fact]
    public void RichTextRejectsUndefinedFormattingValues() {
        Assert.Throws<ArgumentOutOfRangeException>(() => new OfficeRichTextRun(
            "Invalid",
            OfficeLength.Points(12D),
            OfficeColor.Black,
            underlineStyle: (OfficeTextDecorationStyle)99));
        Assert.Throws<ArgumentOutOfRangeException>(() => new OfficeRichTextRun(
            "Invalid",
            OfficeLength.Points(12D),
            OfficeColor.Black,
            baseline: (OfficeTextBaseline)99));
    }

    private static OfficeRasterImage RenderDecoration(OfficeTextDecorationStyle style) {
        var image = new OfficeRasterImage(180, 50, OfficeColor.Transparent);
        var canvas = new OfficeRasterCanvas(image);
        canvas.DrawTextLine(
            "Decoration",
            8D,
            8D,
            24D,
            OfficeColor.Black,
            false,
            false,
            OfficeAlignment.Left,
            0D,
            0D,
            0D,
            false,
            false,
            null,
            false,
            false,
            style,
            OfficeTextDecorationStyle.None);
        return image;
    }

    private static OfficeDrawing CreatePlainTextDrawing(bool positioned, bool? strikethrough) {
        var drawing = new OfficeDrawing(180D, 50D);
        var font = new OfficeFontInfo("Aptos", 24D, OfficeFontStyle.Regular);
        OfficeTextDecorationStyle underlineStyle = strikethrough == false
            ? OfficeTextDecorationStyle.Single
            : OfficeTextDecorationStyle.None;
        OfficeTextDecorationStyle strikethroughStyle = strikethrough == true
            ? OfficeTextDecorationStyle.Single
            : OfficeTextDecorationStyle.None;
        if (positioned) {
            return drawing.AddPositionedText(
                "Decoration", 8D, 8D, 160D, 34D, font, OfficeColor.Black,
                OfficeAlignment.Left, null, 150D,
                underlineStyle, strikethroughStyle, OfficeTextBaseline.Normal);
        }

        return drawing.AddStyledText(
            "Decoration", 8D, 8D, 160D, 34D, font, OfficeColor.Black,
            OfficeAlignment.Left, null, OfficeTextVerticalAlignment.Top,
            0D, null, null, false, false, false, false, false,
            null, null, underlineStyle, strikethroughStyle,
            OfficeTextBaseline.Normal);
    }

    private static void AssertMethod(string name, params Type[] parameters) =>
        Assert.NotNull(typeof(OfficeTextBlockRenderer).GetMethod(name, parameters));

    private static int CountPaintedPixels(OfficeRasterImage image) =>
        image.GetPixels().Where((_, index) => index % 4 == 3).Count(alpha => alpha != 0);

    private static int CountPaintedRows(byte[] pixels, int width, int minimumY) =>
        Enumerable.Range(minimumY, pixels.Length / (width * 4) - minimumY)
            .Count(y => Enumerable.Range(0, width).Any(x => pixels[((y * width) + x) * 4 + 3] != 0));
}
