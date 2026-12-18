using OfficeIMO.Drawing;
using OfficeIMO.Html;
using OfficeIMO.Html.Pdf;
using OfficeIMO.TestAssets;
using PdfCore = OfficeIMO.Pdf;
using Xunit;

namespace OfficeIMO.Tests;

public sealed partial class HtmlRenderingTests {
    [Fact]
    public void HtmlPdf_UnavailableIconFontOmitsPrivateUseGlyphWithLossReport() {
        const string html = "<style>.icon::before{font-family:MissingIcon;content:'\\F42B'}</style>"
            + "<p class='icon'>Voyager Overview</p>";

        var options = new HtmlPdfExportOptions {
            PdfOptions = { ResourcePolicy = PdfCore.PdfResourcePolicy.CreatePortableDeterministic() }
        };
        PdfCore.PdfDocumentConversionResult result = HtmlConversionDocument.Parse(html).ConvertToPdfWithEvidence(options);
        string extracted = PdfCore.PdfDocument.Load(new System.IO.MemoryStream(result.ToBytes())).ExtractText();

        Assert.Contains("Voyager Overview", extracted, StringComparison.Ordinal);
        Assert.DoesNotContain("\uF42B", extracted, StringComparison.Ordinal);
        PdfCore.PdfConversionWarning omission = Assert.Single(result.Report.Warnings,
            warning => warning.Code == HtmlPdfDiagnosticCodes.UnavailablePrivateUseGlyphOmitted);
        Assert.Equal(OfficeConversionLossKind.Omission, omission.LossKind);
        Assert.Equal("U+F42B", omission.Details["CodePoint"]);
        Assert.ThrowsAny<OfficeConversionException>(() => result.Report.ThrowIfLoss());

        HtmlConversionException strictFailure = Assert.Throws<HtmlConversionException>(() =>
            (HtmlConversionDocument.Parse(html).ToPdf(new HtmlPdfExportOptions {
                LossPolicy = OfficeLossPolicy.Fail,
                PdfOptions = { ResourcePolicy = PdfCore.PdfResourcePolicy.CreatePortableDeterministic() }
            })).ToBytes());
        Assert.Contains(strictFailure.Diagnostics,
            diagnostic => diagnostic.Code == HtmlPdfDiagnosticCodes.UnavailablePrivateUseGlyphOmitted);
    }

    [Fact]
    public void HtmlPdf_UnregisteredIconFontReportsPrivateUseOmission() {
        byte[] iconFont = CreateHtmlRenderTestFont(0xF42B);
        string html = "<style>@font-face{font-family:Icon;src:url('data:font/ttf;base64,"
            + Convert.ToBase64String(iconFont)
            + "')}.icon::before{font-family:Icon;content:'\\F42B'}</style><p class='icon'>Voyager Overview</p>";

        var options = new HtmlPdfExportOptions {
            PdfOptions = { ResourcePolicy = PdfCore.PdfResourcePolicy.CreatePortableDeterministic() }
        };
        options.ResourcePolicy.AllowDocumentFontEmbedding = true;
        PdfCore.PdfDocumentConversionResult result = HtmlConversionDocument.Parse(html).ConvertToPdfWithEvidence(options);
        Assert.Contains(result.Report.Warnings,
            warning => warning.Code == HtmlPdfDiagnosticCodes.UnavailablePrivateUseGlyphOmitted);
        string extracted = PdfCore.PdfReadDocument.Open(result.ToBytes()).ExtractText();

        Assert.DoesNotContain("\uF42B", extracted, StringComparison.Ordinal);
        Assert.Contains("Voyager Overview", extracted, StringComparison.Ordinal);
        Assert.Contains(result.Report.Warnings,
            warning => warning.Code == HtmlPdfDiagnosticCodes.UnavailablePrivateUseGlyphOmitted);
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void HtmlPdf_CallerFontKeepsCoveredPrivateUseGlyph(bool namedFamily) {
        const string glyph = "\uF50E";
        string fontPath = Path.Combine(AppContext.BaseDirectory, "Fonts", "RobotoFlex.ttf");
        var options = new HtmlPdfExportOptions();
        var font = new PdfCore.PdfEmbeddedFontFamily("CallerIcon", File.ReadAllBytes(fontPath));
        if (namedFamily) options.PdfOptions.RegisterNamedFontFamily(font);
        else options.WithEmbeddedFontFamily(font);

        PdfCore.PdfDocumentConversionResult result = HtmlConversionDocument
            .Parse("<p style='font-family:CallerIcon'>" + glyph + " Voyager</p>")
            .ConvertToPdfWithEvidence(options);
        string extracted = PdfCore.PdfDocument.Load(new System.IO.MemoryStream(result.ToBytes())).ExtractText();

        Assert.Contains(glyph, extracted, StringComparison.Ordinal);
        Assert.Contains("Voyager", extracted, StringComparison.Ordinal);
        Assert.DoesNotContain(result.Report.Warnings,
            warning => warning.Code == HtmlPdfDiagnosticCodes.UnavailablePrivateUseGlyphOmitted);
    }

    [Fact]
    public void HtmlPdf_MixedFontVerticalPrivateUseTextExtractsOnlyPaintedGlyph() {
        const string glyph = "\uF50E";
        string fontPath = Path.Combine(AppContext.BaseDirectory, "Fonts", "RobotoFlex.ttf");
        var options = new HtmlPdfExportOptions {
            PdfOptions = { ResourcePolicy = PdfCore.PdfResourcePolicy.CreatePortableDeterministic() }
        };
        options.PdfOptions.RegisterNamedFontFamily(
            new PdfCore.PdfEmbeddedFontFamily("CallerIcon", File.ReadAllBytes(fontPath)));
        string html = "<p style='writing-mode:vertical-rl;text-orientation:upright'>"
            + "<span style='font-family:CallerIcon'>" + glyph + "</span>"
            + "<span style='font-family:MissingIcon'>" + glyph + "</span></p>";

        HtmlRenderDocument rendered = HtmlRenderTestDriver.Render(html);
        Assert.Contains(EnumerateRenderVisuals(rendered.Pages[0].Scene).OfType<HtmlRenderLogicalTextGroup>(),
            group => group.Text.Contains(glyph + glyph, StringComparison.Ordinal));

        PdfCore.PdfDocumentConversionResult result = HtmlConversionDocument.Parse(html).ConvertToPdfWithEvidence(options);
        string extracted = PdfCore.PdfDocument.Load(new System.IO.MemoryStream(result.ToBytes())).ExtractText();

        Assert.Equal(1, extracted.Count(character => character == glyph[0]));
        Assert.Contains(result.Report.Warnings,
            warning => warning.Code == HtmlPdfDiagnosticCodes.UnavailablePrivateUseGlyphOmitted);
    }

    [Theory]
    [InlineData("\uF42B", "")]
    [InlineData("A\uF42BB", "AB")]
    public void HtmlPdf_VerticalLogicalTextOmitsUnavailableIconWithoutStaleActualText(
        string sourceText,
        string expectedText) {
        string html = "<p style='writing-mode:vertical-rl;text-orientation:upright;font-family:MissingIcon'>"
            + sourceText + "</p>";

        var options = new HtmlPdfExportOptions {
            PdfOptions = { ResourcePolicy = PdfCore.PdfResourcePolicy.CreatePortableDeterministic() }
        };
        PdfCore.PdfDocumentConversionResult result = HtmlConversionDocument.Parse(html).ConvertToPdfWithEvidence(options);
        string extracted = PdfCore.PdfDocument.Load(new System.IO.MemoryStream(result.ToBytes())).ExtractText();

        Assert.DoesNotContain("\uF42B", extracted, StringComparison.Ordinal);
        if (expectedText.Length > 0) Assert.Contains(expectedText, extracted, StringComparison.Ordinal);
        Assert.Contains(result.Report.Warnings,
            warning => warning.Code == HtmlPdfDiagnosticCodes.UnavailablePrivateUseGlyphOmitted);
    }

    [Fact]
    public void HtmlRender_KeepsRtlGlyphPositionsAlignedWithScopedFontKerning() {
        byte[] fontData = CreateHtmlRenderTestFont(0x05D0, kerningAdjustment: -100);
        string encoded = Convert.ToBase64String(fontData);
        string html = "<style>@font-face{font-family:'Kerned Hebrew';src:url('data:font/ttf;base64,"
            + encoded
            + "')}</style><p dir='rtl' style=\"margin:0;font-family:'Kerned Hebrew';font-size:20px\">\u05D0\u05D0\u05D0</p>";

        HtmlRenderDocument rendered = HtmlRenderTestDriver.Render(HtmlConversionDocument.Parse(html));
        HtmlRenderLogicalTextGroup group = Assert.Single(
            EnumerateRenderVisuals(rendered.Pages[0].Scene).OfType<HtmlRenderLogicalTextGroup>(),
            item => item.Text == "\u05D0\u05D0\u05D0");
        IReadOnlyList<HtmlRenderText> glyphs = group.Visuals.OfType<HtmlRenderText>().ToList();

        Assert.NotEmpty(glyphs);
        Assert.Equal(26D, group.Width, 6); // 3 * 500 units minus the two 100-unit kern pairs.
        Assert.Equal(26D, glyphs.Sum(glyph => glyph.TextAdvanceWidth ?? 0D), 6);
        Assert.Equal(group.X, glyphs.Min(glyph => glyph.X), 6);
        Assert.Equal(group.X + group.Width, glyphs.Max(glyph => glyph.X + glyph.Width), 6);
        var origins = new List<double>();
        foreach (HtmlRenderText visual in glyphs.OrderBy(item => item.X)) {
            if (visual.PreparedShaping is OfficePreparedTextShaping prepared) {
                OfficeTrueTypeFont font = Assert.IsType<OfficeTrueTypeFont>(prepared.Program);
                OfficeTrueTypeFont.ShapedTextRun run = font.CreateShapedTextRun(prepared.Text, prepared.Result);
                double cursor = visual.X;
                foreach (OfficeTrueTypeFont.PositionedGlyph glyph in run._glyphs) {
                    Assert.Equal(1, glyph.GlyphId);
                    origins.Add(cursor + 20D * glyph.OffsetX / font.UnitsPerEm);
                    cursor += 20D * glyph.AdvanceWidth / font.UnitsPerEm;
                }
            } else origins.Add(visual.X);
        }
        Assert.Collection(origins,
            origin => Assert.Equal(0D, origin - group.X, 6),
            origin => Assert.Equal(8D, origin - group.X, 6),
            origin => Assert.Equal(16D, origin - group.X, 6));
        rendered.ThrowIfLoss();
    }

    [Fact]
    public void HtmlRender_UsesSharedGlyphCoveragePlanAcrossFontFamilyFallbacks() {
        string emoji = char.ConvertFromUtf32(0x1F600);
        byte[] emojiFont = ManagedTextShapingTestAssets.CreateFont(0x1F600);
        byte[] hebrewFont = ManagedTextShapingTestAssets.CreateFont(0x05D0);
        string html = "<style>@page{size:80px 40px;margin:0}body,p{margin:0}"
            + "@font-face{font-family:'Emoji Demo';src:url(\"data:font/ttf;base64," + Convert.ToBase64String(emojiFont) + "\")}"
            + "@font-face{font-family:'Hebrew Demo';src:url(\"data:font/ttf;base64," + Convert.ToBase64String(hebrewFont) + "\")}"
            + "p{font-family:'Emoji Demo','Hebrew Demo',sans-serif;font-size:20px;line-height:24px}"
            + "</style><p>" + emoji + "\u05D0" + emoji + "</p>";

        var options = new HtmlPdfExportOptions {
            SystemFontFallback = false,
            PdfOptions = { ResourcePolicy = PdfCore.PdfResourcePolicy.CreatePortableDeterministic() }
        };
        HtmlConversionDocument document = HtmlConversionDocument.Parse(html);
        HtmlRenderDocument rendered = HtmlRenderTestDriver.Render(document, HtmlPdfRenderedConverter.ResolveRenderOptions(options));
        Assert.Single(rendered.Fonts.Faces, face => face.FamilyName == "Emoji Demo");
        Assert.Single(rendered.Fonts.Faces, face => face.FamilyName == "Hebrew Demo");
        IReadOnlyList<HtmlRenderText> textRuns = rendered.Pages[0].Visuals.OfType<HtmlRenderText>().ToList();

        Assert.Collection(
            textRuns,
            run => {
                Assert.Equal(emoji, run.Text);
                Assert.Equal("Emoji Demo", run.Font.FamilyName);
            },
            run => {
                Assert.Equal("\u05D0", run.Text);
                Assert.Equal("Hebrew Demo", run.Font.FamilyName);
            },
            run => {
                Assert.Equal(emoji, run.Text);
                Assert.Equal("Emoji Demo", run.Font.FamilyName);
            });
        string svg = document.ToSvg(options);
        OfficeRasterImage svgRaster = RasterizeHtmlImageSvg(svg);
        byte[] pngBytes = document.ToImage(options).Bytes;
        Assert.True(OfficePngReader.TryDecode(pngBytes, out OfficeRasterImage? pngRaster));
        foreach (HtmlRenderText run in textRuns) {
            Assert.True(FontFallbackRunHasInk(svgRaster, run), run.Font.FamilyName);
            Assert.True(FontFallbackRunHasInk(pngRaster!, run), run.Font.FamilyName);
        }
        byte[] pdf = (document.ToPdf(options)).ToBytes();
        PdfCore.PdfReadDocument read = PdfCore.PdfReadDocument.Open(pdf);
        Assert.Contains(emoji + "\u05D0" + emoji, read.ExtractText(), StringComparison.Ordinal);
        Assert.Equal(pngBytes, Assert.Single(PdfCore.PdfImageExportExtensions.ToImages(read, new PdfCore.PdfImageExportOptions { Format = OfficeImageExportFormat.Png })).Bytes);
        // Covered bidi paint may use contours instead of PDF text-font resources.
        // The route/ink checks above protect the selected paint; retain its exact
        // program identity without requiring an unused embedded font dictionary.
        Assert.All(textRuns, run => {
            Assert.True(rendered.Fonts.TryResolveFaceForText(run.Text, run.Font.FamilyName, out OfficeFontFace? face,
                run.FontDescriptor, run.Font.Size));
            byte[] expected = run.Font.FamilyName == "Emoji Demo" ? emojiFont : hebrewFont;
            Assert.Equal(OfficeTrueTypeFont.LoadOrNull(expected)!.Fingerprint, face!.Program.Fingerprint);
        });
        rendered.ThrowIfLoss();
    }

    private static bool FontFallbackRunHasInk(OfficeRasterImage image, HtmlRenderText run) {
        int left = Math.Max(0, (int)Math.Floor(run.X));
        int right = Math.Min(image.Width, (int)Math.Ceiling(run.X + (run.TextAdvanceWidth ?? run.Width)));
        int top = Math.Max(0, (int)Math.Floor(run.Y));
        int bottom = Math.Min(image.Height, (int)Math.Ceiling(run.Y + run.Height));
        for (int y = top; y < bottom; y++) {
            for (int x = left; x < right; x++) {
                OfficeColor pixel = image.GetPixel(x, y);
                if (pixel.A > 0 && pixel.R < 100 && pixel.G < 100 && pixel.B < 100) return true;
            }
        }
        return false;
    }

    [Fact]
    public void HtmlRender_ActivatesDataUriFontFacesForLayoutAndImageBackends() {
        string emoji = char.ConvertFromUtf32(0x1F600);
        byte[] fontData = CreateHtmlRenderTestFont();
        string html = "<style>"
            + "@font-face{font-family:'Scoped Demo';src:url(\"data:font/ttf;base64," + Convert.ToBase64String(fontData) + "\") format('truetype');}"
            + ".scoped{font-family:'Scoped Demo',sans-serif;font-size:100px;line-height:1}"
            + ".fallback{font-family:Arial,sans-serif;font-size:100px;line-height:1}"
            + "</style><p style='margin:0'><span class='scoped'>" + emoji + emoji + "</span><span class='fallback'>BB</span></p>";

        HtmlRenderDocument rendered = HtmlRenderTestDriver.Render(HtmlConversionDocument.Parse(html), new HtmlRenderOptions {
            Mode = HtmlRenderMode.Continuous,
            ViewportWidth = 500D,
            Margins = HtmlRenderMargins.All(8D)
        });

        HtmlRenderText scoped = Assert.Single(rendered.Pages[0].Visuals.OfType<HtmlRenderText>(), text => text.Text == emoji + emoji);
        HtmlRenderText fallback = Assert.Single(rendered.Pages[0].Visuals.OfType<HtmlRenderText>(), text => text.Text == "BB");
        Assert.Single(rendered.Fonts.Faces);
        Assert.Single(rendered.Pages[0].Fonts.Faces);
        Assert.Equal(100D, fallback.X - scoped.X, 6);
        Assert.DoesNotContain(rendered.Diagnostics, diagnostic => diagnostic.Code == HtmlRenderDiagnosticCodes.FontFaceUnavailable);
        Assert.DoesNotContain(rendered.Diagnostics, diagnostic => diagnostic.Code == HtmlRenderDiagnosticCodes.FontFormatUnsupported);

        OfficeDrawing drawing = rendered.Pages[0].CreateDrawing();
        Assert.Single(drawing.Fonts.Faces);
        string svg = OfficeDrawingSvgExporter.ToSvg(drawing);
        Assert.Contains("@font-face{font-family:\"Scoped Demo\"", svg, StringComparison.Ordinal);
        Assert.Contains(Convert.ToBase64String(fontData), svg, StringComparison.Ordinal);
    }

    [Fact]
    public async Task HtmlRenderAsync_ResolvesAndActivatesExternalFontFacesRelativeToStylesheets() {
        string emoji = char.ConvertFromUtf32(0x1F600);
        byte[] fontData = CreateHtmlRenderTestFont();
        var requested = new List<string>();
        var options = new HtmlRenderOptions {
            Mode = HtmlRenderMode.Continuous,
            ViewportWidth = 400D,
            Margins = HtmlRenderMargins.All(8D),
            ResourceResolver = (request, cancellationToken) => {
                requested.Add(request.Uri.AbsoluteUri);
                if (request.Uri.AbsoluteUri == "https://assets.example.test/css/site.css") {
                    const string css = "@font-face{font-family:'Remote Demo';src:url('../fonts/demo.ttf') format('truetype');}.remote{font-family:'Remote Demo',sans-serif;font-size:100px;line-height:1}";
                    return Task.FromResult<HtmlResolvedResource?>(new HtmlResolvedResource(Encoding.UTF8.GetBytes(css), "text/css"));
                }

                if (request.Uri.AbsoluteUri == "https://assets.example.test/fonts/demo.ttf") {
                    return Task.FromResult<HtmlResolvedResource?>(new HtmlResolvedResource(fontData, "font/ttf"));
                }

                return Task.FromResult<HtmlResolvedResource?>(null);
            }
        };

        HtmlRenderDocument rendered = await HtmlRenderTestDriver.RenderAsync(
            "<link rel='stylesheet' href='https://assets.example.test/css/site.css'><p class='remote'>" + emoji + emoji + "</p>",
            options);

        Assert.Equal(new[] {
            "https://assets.example.test/css/site.css",
            "https://assets.example.test/fonts/demo.ttf"
        }, requested);
        OfficeFontFace face = Assert.Single(rendered.Fonts.Faces);
        Assert.Equal("Remote Demo", face.FamilyName);
        Assert.Contains(rendered.Pages[0].Visuals.OfType<HtmlRenderText>(), text => text.Text == emoji + emoji && text.Font.FamilyName.Contains("Remote Demo", StringComparison.Ordinal));
        Assert.DoesNotContain(rendered.Diagnostics, diagnostic => diagnostic.Code == HtmlRenderDiagnosticCodes.StylesheetUrlResourcesPending);
        Assert.DoesNotContain(rendered.Diagnostics, diagnostic => diagnostic.Code == HtmlRenderDiagnosticCodes.FontFaceUnavailable);
    }

    [Fact]
    public async Task HtmlRenderAsync_MissingAlternateFontSourceDoesNotReportVisibleOmission() {
        byte[] fontData = OfficeIMO.TestAssets.ManagedTextShapingTestAssets.CreateFontWithDistinctGlyphs('S', 'a', 'm', 'p', 'l', 'e');
        var options = new HtmlRenderOptions {
            ResourceResolver = (request, cancellationToken) => Task.FromResult<HtmlResolvedResource?>(
                request.Uri.AbsolutePath.EndsWith("/demo.ttf", StringComparison.Ordinal)
                    ? new HtmlResolvedResource(fontData, "font/ttf")
                    : null)
        };

        HtmlRenderDocument rendered = await HtmlRenderTestDriver.RenderAsync(
            "<style>@font-face{font-family:Demo;src:url('https://assets.example.test/demo.ttf') format('truetype'),url('https://assets.example.test/demo.woff') format('woff')}p{font-family:Demo}</style><p>Sample</p>",
            options);

        Assert.Single(rendered.Fonts.Faces);
        HtmlDiagnostic missingAlternate = Assert.Single(rendered.NativeDiagnostics,
            diagnostic => diagnostic.Code == HtmlRenderDiagnosticCodes.ResourceUnavailable);
        Assert.Equal("https://assets.example.test/demo.woff", missingAlternate.Source);
        Assert.Equal(OfficeConversionLossKind.None, missingAlternate.LossKind);
        Assert.DoesNotContain(rendered.Diagnostics, diagnostic => diagnostic.Code == HtmlRenderDiagnosticCodes.FontFaceUnavailable);
        Assert.False(rendered.HasLoss);
    }

    [Fact]
    public async Task HtmlRenderAsync_MissingWholeFontFaceStillReportsApproximation() {
        var options = new HtmlRenderOptions {
            ResourceResolver = (request, cancellationToken) => Task.FromResult<HtmlResolvedResource?>(null)
        };

        HtmlRenderDocument rendered = await HtmlRenderTestDriver.RenderAsync(
            "<style>@font-face{font-family:Missing;src:url('https://assets.example.test/missing.ttf') format('truetype')}p{font-family:Missing}</style><p>Sample</p>",
            options);

        HtmlDiagnostic missingSource = Assert.Single(rendered.NativeDiagnostics,
            diagnostic => diagnostic.Code == HtmlRenderDiagnosticCodes.ResourceUnavailable);
        Assert.Equal(OfficeConversionLossKind.None, missingSource.LossKind);
        HtmlDiagnostic unavailableFace = Assert.Single(rendered.NativeDiagnostics,
            diagnostic => diagnostic.Code == HtmlRenderDiagnosticCodes.FontFaceUnavailable);
        Assert.Equal(OfficeConversionLossKind.Approximation, unavailableFace.LossKind);
        Assert.True(rendered.HasLoss);
    }

    [Theory]
    [InlineData("font/woff2")]
    [InlineData("binary/octet-stream")]
    public async Task HtmlRenderAsync_DiagnosesUnsupportedWebFontFormatsWithoutAddingCodecs(string contentType) {
        var options = new HtmlRenderOptions {
            ResourceResolver = (request, cancellationToken) => Task.FromResult<HtmlResolvedResource?>(
                new HtmlResolvedResource(new byte[] { 0x77, 0x4F, 0x46, 0x32, 1, 2, 3, 4 }, contentType))
        };

        HtmlRenderDocument rendered = await HtmlRenderTestDriver.RenderAsync(
            "<style>@font-face{font-family:Unsupported;src:url('https://assets.example.test/font.woff2') format('woff2')}p{font-family:Unsupported}</style><p>Fallback</p>",
            options);

        Assert.Empty(rendered.Fonts.Faces);
        Assert.Contains(rendered.Diagnostics, diagnostic => diagnostic.Code == HtmlRenderDiagnosticCodes.FontFormatUnsupported);
        Assert.Contains(rendered.Diagnostics, diagnostic => diagnostic.Code == HtmlRenderDiagnosticCodes.FontFaceUnavailable);
    }

    [Theory]
    [InlineData("font/woff")]
    [InlineData("application/octet-stream")]
    [InlineData("binary/octet-stream")]
    [InlineData("BiNaRy/OcTeT-StReAm; profile=font")]
    public async Task HtmlRenderAsync_ActivatesBoundedWoffFontThroughTheSharedDrawingDecoder(string contentType) {
        string marker = char.ConvertFromUtf32(0x1F600);
        byte[] fontData = ManagedTextShapingTestAssets.CreateFont(0x1F600);
        byte[] woff = ManagedTextShapingTestAssets.CreateWoff(fontData);
        var options = new HtmlRenderOptions {
            ResourceResolver = (request, cancellationToken) => Task.FromResult<HtmlResolvedResource?>(
                new HtmlResolvedResource(woff, contentType))
        };

        HtmlRenderDocument rendered = await HtmlRenderTestDriver.RenderAsync(
            "<style>@font-face{font-family:WoffDemo;src:url('https://assets.example.test/font.woff') format('woff')}p{font-family:WoffDemo}</style><p>" + marker + "</p>",
            options);

        OfficeFontFace face = Assert.Single(rendered.Fonts.Faces);
        Assert.Equal("WoffDemo", face.FamilyName);
        Assert.Equal(OfficeFontContainerFormat.OpenType, OfficeFontContainerDecoder.Detect(face.Bytes));
        Assert.True(rendered.Fonts.TryMeasureText(marker, 12D, "WoffDemo", OfficeFontStyle.Regular, out double width));
        Assert.True(width > 0D);
        Assert.DoesNotContain(rendered.Diagnostics, diagnostic => diagnostic.Code == HtmlRenderDiagnosticCodes.ResourceContentTypeRejected);
        Assert.DoesNotContain(rendered.Diagnostics, diagnostic => diagnostic.Code == HtmlRenderDiagnosticCodes.FontFormatUnsupported);
        Assert.DoesNotContain(rendered.Diagnostics, diagnostic => diagnostic.Code == HtmlRenderDiagnosticCodes.FontFaceUnavailable);
    }

    [Fact]
    public void HtmlRender_UsesUnicodeRangeConstrainedFacesFromOneCssFamily() {
        byte[] font = ManagedTextShapingTestAssets.CreateFont('A', 0x05D0);
        string encoded = Convert.ToBase64String(font);
        string html = "<style>"
            + "@font-face{font-family:Scoped;src:url('data:font/ttf;base64," + encoded + "');unicode-range:U+0000-007F}"
            + "@font-face{font-family:Scoped;src:url('data:font/ttf;base64," + encoded + "');unicode-range:U+0590-05FF}"
            + "p{font-family:Scoped;font-size:20px}"
            + "</style><p>A\u05D0</p>";

        HtmlRenderDocument rendered = HtmlRenderTestDriver.Render(HtmlConversionDocument.Parse(html));
        IReadOnlyList<HtmlRenderText> runs = rendered.Pages[0].Visuals.OfType<HtmlRenderText>().ToList();

        Assert.Equal(2, rendered.Fonts.Faces.Count);
        Assert.Equal(2, rendered.Fonts.Faces.Select(face => face.ResourceFamilyName).Distinct(StringComparer.Ordinal).Count());
        Assert.Collection(
            runs,
            run => {
                Assert.Equal("A", run.Text);
                Assert.StartsWith("Scoped__officeimo_", run.Font.FamilyName, StringComparison.Ordinal);
            },
            run => {
                Assert.Equal("\u05D0", run.Text);
                Assert.StartsWith("Scoped__officeimo_", run.Font.FamilyName, StringComparison.Ordinal);
                Assert.NotEqual(runs[0].Font.FamilyName, run.Font.FamilyName);
            });
        Assert.DoesNotContain(rendered.Diagnostics, diagnostic => diagnostic.Code == HtmlRenderDiagnosticCodes.FontFaceInvalid);

        string svg = HtmlConversionDocument.Parse(html).ToSvg();
        OfficeRasterImage svgRaster = RasterizeHtmlImageSvg(svg);
        Assert.All(runs, run => Assert.True(FontFallbackRunHasInk(svgRaster, run), run.Font.FamilyName));
    }

    [Fact]
    public void HtmlRender_SelectsNumericWeightStretchAndObliqueFontFaces() {
        string encoded = Convert.ToBase64String(ManagedTextShapingTestAssets.CreateFont('A', 'B', 'C'));
        string source = "src:url('data:font/ttf;base64," + encoded + "');";
        string html = "<style>"
            + "@font-face{font-family:Scoped;" + source + "font-weight:300}"
            + "@font-face{font-family:Scoped;" + source + "font-weight:500}"
            + "@font-face{font-family:Scoped;" + source + "font-weight:700;font-stretch:condensed}"
            + "@font-face{font-family:Scoped;" + source + "font-weight:700;font-style:oblique 10deg}"
            + "@font-face{font-family:Scoped;" + source + "font-weight:700;font-style:oblique 20deg}"
            + "span{font-family:Scoped;font-size:20px}"
            + "</style><span style='font-weight:450'>A</span>"
            + "<span style='font-weight:650;font-stretch:condensed'>B</span>"
            + "<span style='font-weight:700;font-style:oblique 16deg'>C</span>";

        HtmlRenderDocument rendered = HtmlRenderTestDriver.Render(HtmlConversionDocument.Parse(html));
        HtmlRenderText[] runs = rendered.Pages[0].Visuals.OfType<HtmlRenderText>().ToArray();

        Assert.Equal(5, rendered.Fonts.Faces.Count);
        Assert.Equal(500, Assert.Single(rendered.Fonts.Faces, face => face.ResourceFamilyName == runs[0].Font.FamilyName).Descriptor.Weight);
        Assert.Equal(75D, Assert.Single(rendered.Fonts.Faces, face => face.ResourceFamilyName == runs[1].Font.FamilyName).Descriptor.StretchPercent);
        Assert.Equal(20D, Assert.Single(rendered.Fonts.Faces, face => face.ResourceFamilyName == runs[2].Font.FamilyName).Descriptor.ObliqueAngleDegrees);
        Assert.DoesNotContain(rendered.Diagnostics, diagnostic => diagnostic.Code == HtmlRenderDiagnosticCodes.FontFaceInvalid);
    }

    [Fact]
    public void HtmlRender_KeepsRawFontDescriptorsAlignedWithApplicableMediaRules() {
        string encoded = Convert.ToBase64String(ManagedTextShapingTestAssets.CreateFont('A'));
        string source = "src:url('data:font/ttf;base64," + encoded + "');";
        string html = "<style>"
            + "@media screen{@font-face{font-family:Scoped;" + source + "font-weight:300;font-style:oblique 10deg}}"
            + "@media print{@font-face{font-family:Scoped;" + source + "font-weight:700;font-style:oblique 20deg}}"
            + "p{font-family:Scoped;font-weight:700;font-style:oblique 18deg}"
            + "</style><p>A</p>";

        HtmlRenderDocument rendered = HtmlRenderTestDriver.Render(
            HtmlConversionDocument.Parse(html),
            new HtmlRenderOptions { Mode = HtmlRenderMode.Paged });

        OfficeFontFace face = Assert.Single(rendered.Fonts.Faces);
        Assert.Equal(700, face.Descriptor.Weight);
        Assert.Equal(OfficeFontSlant.Oblique, face.Descriptor.Slant);
        Assert.Equal(20D, face.Descriptor.ObliqueAngleDegrees);
        Assert.Contains(rendered.Pages[0].Visuals.OfType<HtmlRenderText>(), text => text.Font.FamilyName == face.ResourceFamilyName);
    }

    [Fact]
    public void HtmlRender_DiagnosesInvalidUnicodeRangeWithoutActivatingTheFace() {
        string encoded = Convert.ToBase64String(ManagedTextShapingTestAssets.CreateFont('A'));
        string html = "<style>@font-face{font-family:Scoped;src:url('data:font/ttf;base64,"
            + encoded
            + "');unicode-range:U+110000}p{font-family:Scoped}</style><p>A</p>";

        HtmlRenderDocument rendered = HtmlRenderTestDriver.Render(HtmlConversionDocument.Parse(html));

        Assert.Empty(rendered.Fonts.Faces);
        Assert.Contains(rendered.Diagnostics, diagnostic => diagnostic.Code == HtmlRenderDiagnosticCodes.FontFaceInvalid);
    }

    [Fact]
    public void HtmlRender_RejectsOversizedFontDataBeforeActivationAndBoundsItsDiagnostic() {
        string data = Convert.ToBase64String(CreateHtmlRenderTestFont());
        string html = "<style>@font-face{font-family:TooLarge;src:url(\"data:font/ttf;base64,"
            + data
            + "\")}p{font-family:TooLarge}</style><p>Fallback</p>";

        HtmlRenderDocument rendered = HtmlRenderTestDriver.Render(HtmlConversionDocument.Parse(html), new HtmlRenderOptions {
            MaxResourceBytes = 32L,
            MaxTotalResourceBytes = 32L
        });

        Assert.Empty(rendered.Fonts.Faces);
        HtmlDiagnostic diagnostic = Assert.Single(
            rendered.NativeDiagnostics,
            item => item.Code == HtmlRenderDiagnosticCodes.ResourceByteLimitExceeded);
        Assert.NotNull(diagnostic.Source);
        Assert.True(diagnostic.Source!.Length < 256);
        Assert.Contains("data:font/ttf;base64,...", diagnostic.Source, StringComparison.Ordinal);
    }

    [Fact]
    public void HtmlPdf_DirectRenderer_EmbedsAnActiveWebFontFaceWhenAPlatformTtfIsAvailable() {
        OfficeTrueTypeFont? font = OfficeTrueTypeFont.LoadDefaultOrNull();
        string? fontPath = font?.SourcePath;
        if (font == null
            || string.IsNullOrWhiteSpace(fontPath)
            || !string.Equals(Path.GetExtension(fontPath), ".ttf", StringComparison.OrdinalIgnoreCase)) {
            return;
        }

        byte[] fontData = File.ReadAllBytes(fontPath!);
        if (fontData.LongLength > 10L * 1024L * 1024L) {
            return;
        }

        string html = "<style>@font-face{font-family:'Pdf Web Demo';src:url(\"data:font/ttf;base64,"
            + Convert.ToBase64String(fontData)
            + "\") format('truetype')}p{font-family:'Pdf Web Demo',sans-serif}</style><p>EmbeddedWebFontMarker</p>";
        HtmlPdfExportOptions options = new HtmlPdfExportOptions();

        PdfCore.PdfDocumentConversionResult result = OfficeIMO.Html.HtmlConversionDocument.Parse(html).ConvertToPdfWithEvidence(options);
        byte[] pdf = result.ToBytes();

        Assert.Contains("EmbeddedWebFontMarker", PdfCore.PdfDocument.Load(new System.IO.MemoryStream(pdf)).ExtractText(), StringComparison.Ordinal);
        Assert.True(PdfCore.PdfDiagnostics.Analyze(pdf).EmbeddedFontCount > 0);
        Assert.DoesNotContain(result.Report.Warnings, diagnostic => diagnostic.Code == HtmlRenderDiagnosticCodes.FontFaceUnavailable);
    }

    [Fact]
    public void HtmlPdf_DirectRenderer_EmbedsWebFontUsedByPathClippedSvgText() {
        OfficeTrueTypeFont? font = OfficeTrueTypeFont.LoadDefaultOrNull();
        string? fontPath = font?.SourcePath;
        if (font == null
            || string.IsNullOrWhiteSpace(fontPath)
            || !string.Equals(Path.GetExtension(fontPath), ".ttf", StringComparison.OrdinalIgnoreCase)) {
            return;
        }

        byte[] fontData = File.ReadAllBytes(fontPath!);
        if (fontData.LongLength > 10L * 1024L * 1024L) {
            return;
        }

        const string svg = "<svg xmlns='http://www.w3.org/2000/svg' viewBox='0 0 180 30'><rect width='180' height='30' fill='white'/><text x='4' y='20' font-family='Pdf Svg Demo' font-size='14'>ClippedSvgFontMarker</text></svg>";
        string html = "<style>@font-face{font-family:'Pdf Svg Demo';src:url(\"data:font/ttf;base64,"
            + Convert.ToBase64String(fontData)
            + "\") format('truetype')}</style><img style='width:180px;height:30px;border-radius:10px' src='data:image/svg+xml;base64,"
            + Convert.ToBase64String(Encoding.UTF8.GetBytes(svg))
            + "' alt='clipped font sample'>";
        HtmlRenderDocument rendered = HtmlRenderTestDriver.Render(HtmlConversionDocument.Parse(html));
        HtmlPdfExportOptions options = new HtmlPdfExportOptions();

        PdfCore.PdfDocumentConversionResult result = OfficeIMO.Html.HtmlConversionDocument.Parse(html).ConvertToPdfWithEvidence(options);
        byte[] pdf = result.ToBytes();

        Assert.Contains(EnumerateRenderVisuals(rendered.Pages[0].Visuals), visual => visual is HtmlRenderPathClipGroup);
        Assert.Contains("ClippedSvgFontMarker", PdfCore.PdfDocument.Load(new System.IO.MemoryStream(pdf)).ExtractText(), StringComparison.Ordinal);
        Assert.True(PdfCore.PdfDiagnostics.Analyze(pdf).EmbeddedFontCount > 0);
        Assert.DoesNotContain(result.Report.Warnings, diagnostic => diagnostic.Code == HtmlRenderDiagnosticCodes.FontFaceUnavailable);
    }

    [Fact]
    public void HtmlPdf_DirectRenderer_EmbedsUnicodeRangeFaceUsedBySvgText() {
        byte[] fontData = ManagedTextShapingTestAssets.CreateFont(' ', 'A');
        const string svg = "<svg xmlns='http://www.w3.org/2000/svg' viewBox='0 0 60 24'><text x='2' y='17' font-family='ScopedSvg' font-size='12'>A</text></svg>";
        string html = "<style>@font-face{font-family:ScopedSvg;src:url('data:font/ttf;base64,"
            + Convert.ToBase64String(fontData)
            + "');unicode-range:U+0020-0041}</style><img style='width:60px;height:24px' src='data:image/svg+xml;base64,"
            + Convert.ToBase64String(Encoding.UTF8.GetBytes(svg))
            + "' alt='scoped font sample'>";

        HtmlRenderDocument rendered = HtmlRenderTestDriver.Render(HtmlConversionDocument.Parse(html));
        byte[] pdf = (HtmlConversionDocument.Parse(html).ToPdf(new HtmlPdfExportOptions())).ToBytes();

        HtmlRenderDrawing drawing = Assert.Single(rendered.Pages[0].Visuals.OfType<HtmlRenderDrawing>());
        Assert.Contains(DrawingTestTraversal.Elements(drawing.InnerDrawing).OfType<OfficeDrawingText>(), text => text.Text == "A");
        Assert.True(PdfCore.PdfDiagnostics.Analyze(pdf).EmbeddedFontCount > 0);
    }

    [Fact]
    public void HtmlPdf_DirectRenderer_KeepsPaintedSvgTextVectorAndSearchable() {
        byte[] fontData = ManagedTextShapingTestAssets.CreateFont('A', 'B');
        const string svg = "<svg xmlns='http://www.w3.org/2000/svg' viewBox='0 0 80 28'>"
            + "<defs><linearGradient id='ink'><stop stop-color='red'/><stop offset='1' stop-color='blue'/></linearGradient></defs>"
            + "<text x='4' y='21' font-family='PaintedSvg' font-size='18' fill='url(#ink)' stroke='black'>AB</text></svg>";
        string html = "<style>@page{size:100px 60px;margin:0}body{margin:0}@font-face{font-family:PaintedSvg;src:url('data:font/ttf;base64,"
            + Convert.ToBase64String(fontData)
            + "')}</style><img style='width:80px;height:28px' src='data:image/svg+xml;base64,"
            + Convert.ToBase64String(Encoding.UTF8.GetBytes(svg))
            + "'>";

        HtmlRenderDocument rendered = HtmlRenderTestDriver.Render(HtmlConversionDocument.Parse(html));
        string exportedSvg = HtmlConversionDocument.Parse(html).ToSvg();
        var pdfOptions = new HtmlPdfExportOptions();
        pdfOptions.PdfOptions.CompressContentStreams = false;
        byte[] pdf = (HtmlConversionDocument.Parse(html).ToPdf(pdfOptions)).ToBytes();

        HtmlRenderDrawing visual = Assert.Single(rendered.Pages[0].Visuals.OfType<HtmlRenderDrawing>());
        OfficeDrawingGroup logicalPaint = Assert.Single(
            visual.InnerDrawing.Elements.OfType<OfficeDrawingGroup>(),
            group => group.ActualText == "AB");
        Assert.NotEmpty(logicalPaint.Drawing.Shapes);
        Assert.Contains(System.Xml.Linq.XDocument.Parse(exportedSvg).Descendants(),
            element => element.Attribute("aria-label")?.Value == "AB");
        OfficeDrawing exportedDrawing = HtmlSvgPaintAssertions.Read(Encoding.UTF8.GetBytes(exportedSvg));
        Assert.NotEmpty(DrawingTestTraversal.Elements(exportedDrawing).OfType<OfficeDrawingShape>());
        OfficeRasterImage svgRaster = OfficeDrawingRasterRenderer.Render(exportedDrawing, 4D, OfficeColor.White);
        bool redPaint = false, bluePaint = false;
        for (int y = 0; y < svgRaster.Height; y++)
            for (int x = 0; x < svgRaster.Width; x++) {
                OfficeColor pixel = svgRaster.GetPixel(x, y);
                redPaint |= pixel.R > 150 && pixel.G < 30 && pixel.B < 100;
                bluePaint |= pixel.B > 150 && pixel.G < 30 && pixel.R < 100;
            }
        Assert.True(redPaint && bluePaint, "The SVG must retain both ends of the painted glyph gradient.");
        Assert.Contains("/ActualText", Encoding.ASCII.GetString(pdf), StringComparison.Ordinal);
        Assert.Contains("AB", PdfCore.PdfDocument.Load(new System.IO.MemoryStream(pdf)).ExtractText(), StringComparison.Ordinal);
        Assert.Empty(PdfCore.PdfImageExtractor.ExtractImages(pdf));
    }

    [Fact]
    public void HtmlPdf_DirectRenderer_UsesFallbackFontWhenRegisteredFaceDoesNotCoverRun() {
        byte[] fontData = ManagedTextShapingTestAssets.CreateFont(' ', 'A');
        string html = "<style>@font-face{font-family:Scoped;src:url('data:font/ttf;base64,"
            + Convert.ToBase64String(fontData)
            + "');unicode-range:U+0020,U+0041}p{font-family:Scoped,serif}</style><p>A</p><p>B</p>";
        var options = new HtmlPdfExportOptions {
            PdfOptions = { TextFallbacks = PdfCore.PdfTextFallbackFeatures.None }
        };
        options.ResourcePolicy.AllowSystemFontEmbedding = false;
        options.PdfOptions.CompressContentStreams = false;

        byte[] pdf = (HtmlConversionDocument.Parse(html).ToPdf(options)).ToBytes();
        string rawPdf = Encoding.ASCII.GetString(pdf);

        // The unicode-range resource key is private; the PDF exposes its embedded program's name.
        string embeddedName = PdfCore.PdfOpenTypeFontInspector.Inspect(fontData).FontName;
        Assert.Matches(@"/BaseFont /(?:[A-Z]{6}\+)?" + System.Text.RegularExpressions.Regex.Escape(embeddedName), rawPdf);
        Assert.True(
            rawPdf.Contains("/BaseFont /Times-Roman", StringComparison.Ordinal)
            || rawPdf.Contains("/BaseFont /Helvetica", StringComparison.Ordinal),
            "The uncovered run must use a standard fallback rather than the constrained embedded face.");
        Assert.Contains("B", PdfCore.PdfDocument.Load(new System.IO.MemoryStream(pdf)).ExtractText(), StringComparison.Ordinal);
    }

    [Fact]
    public void HtmlRender_ChargesDecodedWoffFacesToTheOperationWideResourceBudget() {
        byte[] firstOpenType = ManagedTextShapingTestAssets.CreateFont('A');
        byte[] secondOpenType = ManagedTextShapingTestAssets.CreateFont('B');
        byte[] firstWoff = ManagedTextShapingTestAssets.CreateWoff(firstOpenType);
        byte[] secondWoff = ManagedTextShapingTestAssets.CreateWoff(secondOpenType);
        string html = "<style>"
            + "@font-face{font-family:First;src:url('data:font/woff;base64," + Convert.ToBase64String(firstWoff) + "')}"
            + "@font-face{font-family:Second;src:url('data:font/woff;base64," + Convert.ToBase64String(secondWoff) + "')}"
            + "</style><p style='font-family:First'>A</p><p style='font-family:Second'>B</p>";
        var options = new HtmlRenderOptions {
            MaxResourceBytes = Math.Max(firstWoff.Length, secondWoff.Length),
            MaxTotalResourceBytes = firstWoff.Length
                + secondWoff.Length
                + Math.Max(firstOpenType.Length, secondOpenType.Length)
                + 1L
        };

        HtmlRenderDocument rendered = HtmlRenderTestDriver.Render(
            HtmlConversionDocument.Parse(html),
            options);

        Assert.Single(rendered.Fonts.Faces);
        Assert.Contains(rendered.Diagnostics, diagnostic =>
            diagnostic.Code == HtmlRenderDiagnosticCodes.TotalResourceByteLimitExceeded);
    }

    [Fact]
    public void HtmlRender_ChargesARepeatedDataUriFaceAgainstEachConversionsBudget() {
        byte[] font = ManagedTextShapingTestAssets.CreateFont('A');
        string html = "<style>@font-face{font-family:Repeated;src:url('data:font/ttf;base64,"
            + Convert.ToBase64String(font) + "')}</style><p style='font-family:Repeated'>A</p>";
        HtmlRenderDocument Render(long totalBytes) => HtmlRenderTestDriver.Render(
            HtmlConversionDocument.Parse(html),
            new HtmlRenderOptions { MaxResourceBytes = font.Length, MaxTotalResourceBytes = totalBytes });

        // A face already loaded by an earlier conversion is still charged its decoded size.
        Assert.Single(Render(font.Length * 4L).Fonts.Faces);
        HtmlRenderDocument limited = Render(font.Length * 2L);
        Assert.Empty(limited.Fonts.Faces);
        Assert.Contains(limited.Diagnostics, diagnostic =>
            diagnostic.Code == HtmlRenderDiagnosticCodes.TotalResourceByteLimitExceeded);
        Assert.Single(Render(font.Length * 4L).Fonts.Faces);
    }

    [Fact]
    public void HtmlPdf_DirectRenderer_EmbedsWebFontUsedByRepeatedSvgBackgroundText() {
        OfficeTrueTypeFont? font = OfficeTrueTypeFont.LoadDefaultOrNull();
        string? fontPath = font?.SourcePath;
        if (font == null
            || string.IsNullOrWhiteSpace(fontPath)
            || !string.Equals(Path.GetExtension(fontPath), ".ttf", StringComparison.OrdinalIgnoreCase)) {
            return;
        }

        byte[] fontData = File.ReadAllBytes(fontPath!);
        if (fontData.LongLength > 10L * 1024L * 1024L) {
            return;
        }

        const string svg = "<svg xmlns='http://www.w3.org/2000/svg' viewBox='0 0 120 24'>"
            + "<text x='2' y='17' font-family='Pdf Tile Demo' font-size='12'>TiledFontMarker</text></svg>";
        string html = "<style>@font-face{font-family:'Pdf Tile Demo';src:url(\"data:font/ttf;base64,"
            + Convert.ToBase64String(fontData)
            + "\") format('truetype')}</style><div style=\"width:240px;height:48px;background-image:url('data:image/svg+xml;base64,"
            + Convert.ToBase64String(Encoding.UTF8.GetBytes(svg))
            + "');background-size:120px 24px;background-repeat:repeat\"></div>";

        HtmlRenderDocument rendered = HtmlRenderTestDriver.Render(HtmlConversionDocument.Parse(html));
        PdfCore.PdfDocumentConversionResult result = HtmlConversionDocument.Parse(html).ConvertToPdfWithEvidence(new HtmlPdfExportOptions());
        byte[] pdf = result.ToBytes();

        HtmlRenderDrawing background = Assert.Single(
            rendered.Pages[0].Visuals.OfType<HtmlRenderDrawing>(),
            visual => visual.Source != null && visual.Source.Contains(":background-image", StringComparison.Ordinal));
        Assert.Single(background.InnerDrawing.Elements.OfType<OfficeDrawingTilingPattern>());
        Assert.Contains("TiledFontMarker", PdfCore.PdfDocument.Load(new System.IO.MemoryStream(pdf)).ExtractText(), StringComparison.Ordinal);
        Assert.True(PdfCore.PdfDiagnostics.Analyze(pdf).EmbeddedFontCount > 0);
        Assert.DoesNotContain(result.Report.Warnings, diagnostic => diagnostic.Code == HtmlRenderDiagnosticCodes.FontFaceUnavailable);
    }

    [Fact]
    public void HtmlPdf_DirectRenderer_ActivatesManagedFallbackForUnicodeRepeatedSvgBackgroundText() {
        const string marker = "שלום";
        const string svg = "<svg xmlns='http://www.w3.org/2000/svg' viewBox='0 0 120 24'>"
            + "<text x='2' y='17' font-size='12'>" + marker + "</text></svg>";
        string html = "<div style=\"width:240px;height:48px;background-image:url('data:image/svg+xml;base64,"
            + Convert.ToBase64String(Encoding.UTF8.GetBytes(svg))
            + "');background-size:120px 24px;background-repeat:repeat\"></div>";

        HtmlRenderDocument rendered = HtmlRenderTestDriver.Render(HtmlConversionDocument.Parse(html));

        HtmlRenderDrawing background = Assert.Single(
            rendered.Pages[0].Visuals.OfType<HtmlRenderDrawing>(),
            visual => visual.Source != null && visual.Source.Contains(":background-image", StringComparison.Ordinal));
        Assert.Single(background.InnerDrawing.Elements.OfType<OfficeDrawingTilingPattern>());
        Assert.Equal(
            PdfCore.PdfTextFallbackFeatures.Default,
            HtmlPdfRenderedConverter.ResolveTextFallbackFeatures(rendered, PdfCore.PdfTextFallbackFeatures.Default));
    }

    [Fact]
    public void HtmlPdf_DirectRenderer_EmbedsWebFontsWithoutConsumingStandardFontSlots() {
        OfficeTrueTypeFont? font = OfficeTrueTypeFont.LoadDefaultOrNull();
        string? fontPath = font?.SourcePath;
        if (font == null
            || string.IsNullOrWhiteSpace(fontPath)
            || !string.Equals(Path.GetExtension(fontPath), ".ttf", StringComparison.OrdinalIgnoreCase)) {
            return;
        }

        byte[] fontData = File.ReadAllBytes(fontPath!);
        if (fontData.LongLength > 10L * 1024L * 1024L) return;
        string encoded = Convert.ToBase64String(fontData);
        string html = "<style>"
            + "@font-face{font-family:WebOne;src:url('data:font/ttf;base64," + encoded + "')}"
            + "@font-face{font-family:WebTwo;src:url('data:font/ttf;base64," + encoded + "')}"
            + ".one{font-family:WebOne}.two{font-family:WebTwo}.serif{font-family:'Times New Roman'}.mono{font-family:Courier}"
            + "</style><p class='one'>Web one</p><p class='two'>Web two</p><p class='serif'>Standard serif</p><p class='mono'>Standard mono</p>";
        HtmlPdfExportOptions options = new HtmlPdfExportOptions();
        options.ResourcePolicy.AllowSystemFontEmbedding = false;

        PdfCore.PdfDocumentConversionResult result = OfficeIMO.Html.HtmlConversionDocument.Parse(html).ConvertToPdfWithEvidence(options);
        byte[] pdf = result.ToBytes();
        string rawPdf = Encoding.ASCII.GetString(pdf);

        Assert.Contains("/BaseFont /Times-Roman", rawPdf, StringComparison.Ordinal);
        Assert.Contains("/BaseFont /Courier", rawPdf, StringComparison.Ordinal);
        Assert.Matches(@"/BaseFont /(?:[A-Z]{6}\+)?" + System.Text.RegularExpressions.Regex.Escape("WebOne-Regular"), rawPdf);
        Assert.Matches(@"/BaseFont /(?:[A-Z]{6}\+)?" + System.Text.RegularExpressions.Regex.Escape("WebTwo-Regular"), rawPdf);
        Assert.DoesNotContain(result.Report.Warnings, diagnostic => diagnostic.Code == HtmlPdfDiagnosticCodes.RenderedFontFamilyLimitExceeded);
    }

    [Fact]
    public void HtmlPdf_DirectRenderer_EmbedsMoreThanThreeActiveWebFontFamilies() {
        OfficeTrueTypeFont? font = OfficeTrueTypeFont.LoadDefaultOrNull();
        string? fontPath = font?.SourcePath;
        if (font == null ||
            string.IsNullOrWhiteSpace(fontPath) ||
            !string.Equals(Path.GetExtension(fontPath), ".ttf", StringComparison.OrdinalIgnoreCase)) {
            return;
        }

        byte[] fontData = File.ReadAllBytes(fontPath!);
        if (fontData.LongLength > 10L * 1024L * 1024L) return;
        string encoded = Convert.ToBase64String(fontData);
        string[] families = { "WebAlpha", "WebBravo", "WebCharlie", "WebDelta", "WebEcho" };
        var html = new StringBuilder("<style>");
        foreach (string family in families) {
            html.Append("@font-face{font-family:")
                .Append(family)
                .Append(";src:url('data:font/ttf;base64,")
                .Append(encoded)
                .Append("')}");
        }
        html.Append("</style>");
        foreach (string family in families) {
            html.Append("<p style='font-family:")
                .Append(family)
                .Append("'>")
                .Append(family)
                .Append("</p>");
        }

        PdfCore.PdfDocumentConversionResult result = HtmlConversionDocument.Parse(html.ToString()).ConvertToPdfWithEvidence(new HtmlPdfExportOptions());
        byte[] pdf = result.ToBytes();
        string rawPdf = Encoding.ASCII.GetString(pdf);
        string extracted = PdfCore.PdfDocument.Load(new System.IO.MemoryStream(pdf)).ExtractText();

        foreach (string family in families) {
            Assert.Matches(@"/BaseFont /(?:[A-Z]{6}\+)?" + System.Text.RegularExpressions.Regex.Escape(family + "-Regular"), rawPdf);
            Assert.Contains(family, extracted, StringComparison.Ordinal);
        }
        Assert.DoesNotContain(result.Report.Warnings, diagnostic => diagnostic.Code == HtmlPdfDiagnosticCodes.RenderedFontFamilyLimitExceeded);
    }

    [Fact]
    public void HtmlPdf_DirectRenderer_FallsBackWhenCallerFontsConsumeNamedFamilyBudget() {
        OfficeTrueTypeFont? font = OfficeTrueTypeFont.LoadDefaultOrNull();
        string? fontPath = font?.SourcePath;
        if (font == null ||
            string.IsNullOrWhiteSpace(fontPath) ||
            !string.Equals(Path.GetExtension(fontPath), ".ttf", StringComparison.OrdinalIgnoreCase)) {
            return;
        }

        byte[] fontData = File.ReadAllBytes(fontPath!);
        if (fontData.LongLength > 10L * 1024L * 1024L) return;
        string encoded = Convert.ToBase64String(fontData);
        string html = "<style>"
            + "@font-face{font-family:WithinBudget;src:url('data:font/ttf;base64," + encoded + "')}"
            + "@font-face{font-family:BeyondBudget;src:url('data:font/ttf;base64," + encoded + "')}"
            + "</style><p style='font-family:WithinBudget'>Embedded text</p>"
            + "<p style='font-family:BeyondBudget'>Fallback text</p>";
        var options = new HtmlPdfExportOptions {
            PdfOptions = { TextFallbacks = PdfCore.PdfTextFallbackFeatures.None }
        };
        options.ResourcePolicy.AllowSystemFontEmbedding = false;
        for (int index = 0; index < PdfCore.PdfCreateOptions.MaximumNamedFontFamilies - 1; index++) {
            options.PdfOptions.RegisterNamedFontFamily(
                new PdfCore.PdfEmbeddedFontFamily("Reserved" + index.ToString(), new byte[] { 0 }));
        }

        PdfCore.PdfDocumentConversionResult result =
            HtmlConversionDocument.Parse(html).ConvertToPdfWithEvidence(options);
        byte[] pdf = result.ToBytes();
        string rawPdf = Encoding.ASCII.GetString(pdf);
        string extracted = PdfCore.PdfDocument.Load(new System.IO.MemoryStream(pdf)).ExtractText();

        Assert.Matches(@"/BaseFont /(?:[A-Z]{6}\+)?" + System.Text.RegularExpressions.Regex.Escape("WithinBudget-Regular"), rawPdf);
        Assert.DoesNotMatch(@"/BaseFont /(?:[A-Z]{6}\+)?" + System.Text.RegularExpressions.Regex.Escape("BeyondBudget-Regular"), rawPdf);
        Assert.Contains("Embedded text", extracted, StringComparison.Ordinal);
        Assert.Contains("Fallback text", extracted, StringComparison.Ordinal);
    }

    private static byte[] CreateHtmlRenderTestFont(int scalar = 0x1F600, short kerningAdjustment = 0) {
        byte[] cmap = CreateHtmlRenderFormat12Cmap(scalar);
        var tables = new List<(string Tag, byte[] Data)> {
            ("cmap", cmap),
            ("glyf", new byte[4]),
            ("head", CreateHtmlRenderHeadTable()),
            ("hhea", CreateHtmlRenderHheaTable()),
            ("hmtx", new byte[] { 0x01, 0xF4, 0x00, 0x00 }),
            ("loca", new byte[4]),
            ("maxp", new byte[] { 0x00, 0x01, 0x00, 0x00, 0x00, 0x02 })
        };
        if (kerningAdjustment != 0) tables.Add(("kern", CreateHtmlRenderKerningTable(kerningAdjustment)));
        int directoryLength = 12 + tables.Count * 16;
        var offsets = new int[tables.Count];
        int length = directoryLength;
        for (int index = 0; index < tables.Count; index++) {
            offsets[index] = length;
            length += (tables[index].Data.Length + 3) & ~3;
        }

        var font = new byte[length];
        WriteHtmlRenderUInt32(font, 0, 0x00010000);
        WriteHtmlRenderUInt16(font, 4, tables.Count);
        for (int index = 0; index < tables.Count; index++) {
            int record = 12 + index * 16;
            for (int character = 0; character < 4; character++) font[record + character] = (byte)tables[index].Tag[character];
            WriteHtmlRenderUInt32(font, record + 8, (uint)offsets[index]);
            WriteHtmlRenderUInt32(font, record + 12, (uint)tables[index].Data.Length);
            Array.Copy(tables[index].Data, 0, font, offsets[index], tables[index].Data.Length);
        }

        return font;
    }

    private static byte[] CreateHtmlRenderKerningTable(short adjustment) {
        var table = new byte[24];
        WriteHtmlRenderUInt16(table, 2, 1);
        WriteHtmlRenderUInt16(table, 6, 20);
        WriteHtmlRenderUInt16(table, 8, 1);
        WriteHtmlRenderUInt16(table, 10, 1);
        WriteHtmlRenderUInt16(table, 12, 6);
        WriteHtmlRenderUInt16(table, 18, 1);
        WriteHtmlRenderUInt16(table, 20, 1);
        WriteHtmlRenderUInt16(table, 22, unchecked((ushort)adjustment));
        return table;
    }

    private static byte[] CreateHtmlRenderFormat12Cmap(int scalar) {
        var data = new byte[40];
        WriteHtmlRenderUInt16(data, 2, 1);
        WriteHtmlRenderUInt16(data, 4, 3);
        WriteHtmlRenderUInt16(data, 6, 10);
        WriteHtmlRenderUInt32(data, 8, 12);
        WriteHtmlRenderUInt16(data, 12, 12);
        WriteHtmlRenderUInt32(data, 16, 28);
        WriteHtmlRenderUInt32(data, 24, 1);
        WriteHtmlRenderUInt32(data, 28, (uint)scalar);
        WriteHtmlRenderUInt32(data, 32, (uint)scalar);
        WriteHtmlRenderUInt32(data, 36, 1);
        return data;
    }

    private static byte[] CreateHtmlRenderHeadTable() {
        var table = new byte[54];
        WriteHtmlRenderUInt16(table, 18, 1000);
        return table;
    }

    private static byte[] CreateHtmlRenderHheaTable() {
        var table = new byte[36];
        WriteHtmlRenderUInt16(table, 4, 800);
        WriteHtmlRenderUInt16(table, 6, unchecked((ushort)-200));
        WriteHtmlRenderUInt16(table, 34, 1);
        return table;
    }

    private static void WriteHtmlRenderUInt16(byte[] data, int offset, int value) {
        data[offset] = (byte)((value >> 8) & 0xFF);
        data[offset + 1] = (byte)(value & 0xFF);
    }

    private static void WriteHtmlRenderUInt32(byte[] data, int offset, uint value) {
        data[offset] = (byte)((value >> 24) & 0xFF);
        data[offset + 1] = (byte)((value >> 16) & 0xFF);
        data[offset + 2] = (byte)((value >> 8) & 0xFF);
        data[offset + 3] = (byte)(value & 0xFF);
    }
}
