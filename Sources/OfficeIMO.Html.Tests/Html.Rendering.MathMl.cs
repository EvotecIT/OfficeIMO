using OfficeIMO.Drawing;
using OfficeIMO.Html;
using OfficeIMO.Html.Pdf;
using PdfCore = OfficeIMO.Pdf;
using Xunit;

namespace OfficeIMO.Tests;

public sealed partial class HtmlRenderingTests {
    [Fact]
    public void HtmlMathMl_RendersStructuredInlineMathWithMeasuredBaselineAndLogicalText() {
        const string html = "<body style='margin:0'><p style='margin:0;font-size:20px;line-height:24px'>Before "
            + "<math id='fraction' aria-label='x divided by two'><mfrac><mi>x</mi><mn>2</mn></mfrac></math> after</p></body>";
        var options = new HtmlRenderOptions {
            ViewportWidth = 260D,
            ViewportHeight = 100D,
            Margins = HtmlRenderMargins.All(0D),
            BackgroundColor = OfficeColor.Transparent
        };

        HtmlRenderDocument rendered = HtmlRenderTestDriver.Render(HtmlConversionDocument.Parse(html), options);
        HtmlRenderLogicalTextGroup logical = Assert.Single(
            EnumerateMathMlScene(rendered.Pages[0].Scene).OfType<HtmlRenderLogicalTextGroup>(),
            item => item.Source == "math#fraction");
        HtmlRenderDrawing drawing = Assert.Single(logical.Visuals.OfType<HtmlRenderDrawing>());
        OfficeDrawingShape fractionBar = Assert.Single(drawing.Drawing.Elements.OfType<OfficeDrawingShape>());
        OfficeDrawingText numerator = Assert.Single(drawing.Drawing.Elements.OfType<OfficeDrawingText>(), item => item.Text == "x");
        OfficeDrawingText denominator = Assert.Single(drawing.Drawing.Elements.OfType<OfficeDrawingText>(), item => item.Text == "2");

        Assert.Equal("(x)/(2)", logical.Text);
        Assert.Equal("x divided by two", drawing.AltText);
        Assert.Equal("Before \n(x)/(2)\n after", rendered.Text);
        Assert.True(numerator.Y < fractionBar.Y, "Expected the fraction numerator above its bar.");
        Assert.True(denominator.Y > fractionBar.Y, "Expected the fraction denominator below its bar.");
        Assert.DoesNotContain(rendered.Diagnostics, item => item.Code == HtmlRenderDiagnosticCodes.MathMlContentUnsupported);
    }

    [Fact]
    public void HtmlMathMl_InlineFractionAndRootKeepBoundedNeighborGeometry() {
        const string html = "<body style='margin:0;font:20px Arial;line-height:24px'>"
            + "<p style='margin:0'>FractionBefore <math id='fraction' style='font-family:inherit'><mfrac><mi>x</mi><mn>2</mn></mfrac></math> after</p>"
            + "<p style='margin:0'>RootBefore <math id='root' style='font-family:inherit'><msqrt><mi>x</mi></msqrt></math> after</p>"
            + "</body>";
        HtmlRenderDocument rendered = HtmlRenderTestDriver.Render(html, new HtmlRenderOptions {
            ViewportWidth = 360D,
            ViewportHeight = 100D,
            Margins = HtmlRenderMargins.All(0D)
        });
        HtmlRenderDrawing fraction = Assert.Single(
            rendered.Pages[0].Visuals.OfType<HtmlRenderDrawing>(),
            item => item.Source == "math#fraction");
        HtmlRenderDrawing root = Assert.Single(
            rendered.Pages[0].Visuals.OfType<HtmlRenderDrawing>(),
            item => item.Source == "math#root");
        HtmlRenderText fractionText = Assert.Single(
            rendered.Pages[0].Visuals.OfType<HtmlRenderText>(),
            item => item.Text.Contains("FractionBefore", StringComparison.Ordinal));
        HtmlRenderText rootText = Assert.Single(
            rendered.Pages[0].Visuals.OfType<HtmlRenderText>(),
            item => item.Text.Contains("RootBefore", StringComparison.Ordinal));

        double fractionTopDelta = fraction.Y - fractionText.Y;
        Assert.True(
            fractionTopDelta >= -3D && fractionTopDelta <= 1D,
            $"Expected the fraction top to stay close to adjacent text; fraction=({fraction.X},{fraction.Y},{fraction.Width},{fraction.Height}), text=({fractionText.X},{fractionText.Y},{fractionText.Width},{fractionText.Height}).");
        Assert.InRange(fraction.Y + fraction.Height - fractionText.Y - fractionText.Height, 2D, 8D);
        Assert.InRange(
            (root.Y + root.Height / 2D) - (rootText.Y + rootText.Height / 2D),
            -5D,
            5D);
    }

    [Fact]
    public void HtmlMathMl_UsesSharedAccessibleNameResolutionBeforeAltText() {
        const string html = "<span id='math-name'>Quadratic expression</span>"
            + "<math id='formula' aria-labelledby='math-name' alttext='Lower-priority alternative'><mi>x</mi></math>";

        HtmlRenderDocument rendered = HtmlRenderTestDriver.Render(html);
        HtmlRenderDrawing drawing = Assert.Single(
            EnumerateMathMlScene(rendered.Pages[0].Scene).OfType<HtmlRenderDrawing>(),
            item => item.Source == "math#formula");

        Assert.Equal("Quadratic expression", drawing.AltText);
    }

    [Fact]
    public void HtmlMathMl_HonorsBlockDisplayAndAuthoredSizeAcrossSvgAndSearchablePdf() {
        const string html = "<body style='margin:0'><div style='font-size:12px;line-height:14px'>Above</div>"
            + "<math id='root' display='block' aria-label='square root of x' style='width:120px;height:48px'>"
            + "<msqrt><mi>x</mi></msqrt></math><div style='font-size:12px;line-height:14px'>Below</div></body>";
        var options = new HtmlRenderOptions {
            Mode = HtmlRenderMode.Paged,
            PageSize = new OfficePageSize(global::OfficeIMO.OfficeLength.Inches(180D / HtmlRenderOptions.CssPixelsPerInch), global::OfficeIMO.OfficeLength.Inches(120D / HtmlRenderOptions.CssPixelsPerInch)),
            Margins = HtmlRenderMargins.All(0D),
            BackgroundColor = OfficeColor.Transparent
        };

        HtmlConversionDocument source = HtmlConversionDocument.Parse(html);
        HtmlRenderDocument rendered = HtmlRenderTestDriver.Render(source, options);
        HtmlRenderDrawing drawing = Assert.Single(rendered.Pages[0].Visuals.OfType<HtmlRenderDrawing>(), item => item.Source == "math#root");
        HtmlRenderText above = Assert.Single(rendered.Pages[0].Visuals.OfType<HtmlRenderText>(), item => item.Text == "Above");
        HtmlRenderText below = Assert.Single(rendered.Pages[0].Visuals.OfType<HtmlRenderText>(), item => item.Text == "Below");
        string svg = source.ToSvg(options);
        byte[] pdf = (source.ToPdf(new HtmlPdfExportOptions {
            Mode = HtmlRenderMode.Paged,
            PageSize = new OfficePageSize(global::OfficeIMO.OfficeLength.Inches(180D / HtmlRenderOptions.CssPixelsPerInch), global::OfficeIMO.OfficeLength.Inches(120D / HtmlRenderOptions.CssPixelsPerInch)),
            HonorCssPageRules = false,
            Margins = HtmlRenderMargins.All(0D),
            BackgroundColor = OfficeColor.Transparent
        })).ToBytes();
        string pdfText = PdfCore.PdfReadDocument.Open(pdf).ExtractText();

        Assert.Equal(120D, drawing.Width, 3);
        Assert.Equal(48D, drawing.Height, 3);
        Assert.True(drawing.Y >= above.Y + above.Height - 0.01D);
        Assert.True(below.Y >= drawing.Y + drawing.Height - 0.01D);
        Assert.Contains("sqrt(x)", rendered.Text, StringComparison.Ordinal);
        Assert.Contains("\U0001D465", SvgPaintedText.Read(svg), StringComparison.Ordinal);
        Assert.Contains("sqrt(x)", pdfText, StringComparison.Ordinal);
        Assert.Equal(pdfText.IndexOf("sqrt(x)", StringComparison.Ordinal), pdfText.LastIndexOf("sqrt(x)", StringComparison.Ordinal));
        Assert.Empty(PdfCore.PdfImageExtractor.ExtractImages(pdf));
    }

    [Fact]
    public void HtmlMathMl_UsesDiagnosedTextFallbackForMalformedPresentationStructure() {
        const string html = "<body style='margin:0'><math id='broken'><mfrac><mi>x</mi></mfrac></math></body>";
        var options = new HtmlRenderOptions {
            ViewportWidth = 120D,
            ViewportHeight = 60D,
            Margins = HtmlRenderMargins.All(0D)
        };

        HtmlRenderDocument rendered = HtmlRenderTestDriver.Render(HtmlConversionDocument.Parse(html), options);

        HtmlDiagnostic diagnostic = Assert.Single(rendered.NativeDiagnostics, item => item.Code == HtmlRenderDiagnosticCodes.MathMlContentUnsupported);
        Assert.Equal(OfficeConversionLossKind.Approximation, diagnostic.LossKind);
        Assert.Contains("\U0001D465", rendered.Text, StringComparison.Ordinal);
        Assert.DoesNotContain(rendered.Pages[0].Visuals, item => item is HtmlRenderDrawing drawing && drawing.Source == "math#broken");
    }

    [Fact]
    public void HtmlMathMl_DiagnosesUnsupportedElementsWhileRetainingChildContent() {
        const string html = "<body style='margin:0'><math id='action'><maction><mi>x</mi></maction></math></body>";
        var options = new HtmlRenderOptions {
            ViewportWidth = 120D,
            ViewportHeight = 60D,
            Margins = HtmlRenderMargins.All(0D)
        };

        HtmlRenderDocument rendered = HtmlRenderTestDriver.Render(HtmlConversionDocument.Parse(html), options);

        HtmlDiagnostic diagnostic = Assert.Single(rendered.NativeDiagnostics, item => item.Code == HtmlRenderDiagnosticCodes.MathMlContentUnsupported);
        Assert.Equal("maction", diagnostic.Detail);
        Assert.Equal("x", rendered.Text);
        Assert.Contains(rendered.Pages[0].Visuals, item => item is HtmlRenderDrawing drawing && drawing.Source == "math#action");
    }

    [Theory]
    [InlineData("displaystyle='true'", "displaystyle")]
    [InlineData("mathbackground='yellow'", "mathbackground")]
    [InlineData("mathcolor='red'", "mathcolor")]
    [InlineData("mathsize='20px'", "mathsize")]
    [InlineData("scriptlevel='1'", "scriptlevel")]
    [InlineData("style='color:red'", "style")]
    public void HtmlMathMl_DiagnosesIgnoredMstylePresentation(string attribute, string expectedAttribute) {
        string html = "<math><mstyle " + attribute + "><mi>x</mi></mstyle></math>";

        HtmlRenderDocument rendered = HtmlRenderTestDriver.Render(html);

        HtmlDiagnostic diagnostic = Assert.Single(rendered.NativeDiagnostics, item => item.Code == HtmlRenderDiagnosticCodes.MathMlContentUnsupported);
        Assert.Equal("mstyle[" + expectedAttribute + "]", diagnostic.Detail);
        Assert.Contains("x", rendered.Text, StringComparison.Ordinal);
    }

    [Theory]
    [InlineData("circle", "menclose[notation=circle]")]
    [InlineData("updiagonalstrike circle", "menclose[notation=updiagonalstrike circle]")]
    [InlineData("", "menclose[notation=longdiv]")]
    public void HtmlMathMl_DiagnosesMencloseNotationsThatTheSharedModelCannotRepresent(string notation, string expectedDetail) {
        string attribute = notation.Length == 0 ? string.Empty : " notation='" + notation + "'";
        string html = "<body style='margin:0'><math><menclose" + attribute + "><mi>x</mi></menclose></math></body>";

        HtmlRenderDocument rendered = HtmlRenderTestDriver.Render(html, new HtmlRenderOptions { ViewportWidth = 120D, ViewportHeight = 60D });

        HtmlDiagnostic diagnostic = Assert.Single(rendered.NativeDiagnostics, item => item.Code == HtmlRenderDiagnosticCodes.MathMlContentUnsupported);
        Assert.Equal(expectedDetail, diagnostic.Detail);
        Assert.Equal(OfficeConversionLossKind.Approximation, diagnostic.LossKind);
        Assert.Contains("x", rendered.Text, StringComparison.Ordinal);
    }

    [Theory]
    [InlineData("<mpadded width='2em'><mi>x</mi></mpadded>", "mpadded[width]")]
    [InlineData("<mpadded width='0'><mi>x</mi></mpadded>", "mpadded[width]")]
    [InlineData("<mpadded voffset='1px' height='0'><mi>x</mi></mpadded>", "mpadded[voffset]")]
    public void HtmlMathMl_DiagnosesPaddingThatTheSharedModelCannotRepresent(string content, string expectedDetail) {
        HtmlRenderDocument rendered = HtmlRenderTestDriver.Render("<math>" + content + "</math>");

        Assert.Equal(expectedDetail, Assert.Single(rendered.NativeDiagnostics, item => item.Code == HtmlRenderDiagnosticCodes.MathMlContentUnsupported).Detail);
        Assert.Contains("x", rendered.Text, StringComparison.Ordinal);
    }

    [Theory]
    [InlineData("<menclose notation='box'><mi>x</mi></menclose>")]
    [InlineData("<menclose notation='box updiagonalstrike downdiagonalstrike'><mi>x</mi></menclose>")]
    [InlineData("<mpadded height='0px' depth='0em'><mi>x</mi></mpadded>")]
    [InlineData("<mi>x</mi><mpadded width='0'><mphantom><mi>y</mi></mphantom></mpadded>")]
    [InlineData("<mi>x</mi><mpadded width='0'><mstyle><mrow><mphantom><mi>y</mi></mphantom></mrow></mstyle></mpadded>")]
    [InlineData("<mpadded width='+0' height='-0px'><mi>x</mi></mpadded>")]
    public void HtmlMathMl_RepresentsBoxesStrikesAndZeroPaddingWithoutAContentWarning(string content) {
        string html = "<body style='margin:0'><math>" + content + "</math></body>";

        HtmlRenderDocument rendered = HtmlRenderTestDriver.Render(html, new HtmlRenderOptions { ViewportWidth = 120D, ViewportHeight = 60D });

        Assert.DoesNotContain(rendered.Diagnostics, item => item.Code == HtmlRenderDiagnosticCodes.MathMlContentUnsupported);
        Assert.Contains("x", rendered.Text, StringComparison.Ordinal);
    }

    private static IEnumerable<HtmlRenderVisual> EnumerateMathMlScene(IEnumerable<HtmlRenderVisual> visuals) {
        foreach (HtmlRenderVisual visual in visuals) {
            yield return visual;
            IEnumerable<HtmlRenderVisual>? children = visual switch {
                HtmlRenderSemanticGroup semantic => semantic.Visuals,
                HtmlRenderLogicalTextGroup logical => logical.Visuals,
                HtmlRenderClipGroup clip => clip.Visuals,
                HtmlRenderPathClipGroup pathClip => pathClip.Visuals,
                HtmlRenderEffectGroup effect => effect.Visuals,
                HtmlRenderFormField form => form.Visuals,
                _ => null
            };
            if (children == null) continue;
            foreach (HtmlRenderVisual child in EnumerateMathMlScene(children)) yield return child;
        }
    }
}
