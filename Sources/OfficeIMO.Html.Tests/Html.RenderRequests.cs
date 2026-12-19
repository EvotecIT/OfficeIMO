using OfficeIMO.Drawing;
using OfficeIMO.Html;
using OfficeIMO.Html.Pdf;
using Xunit;
using OfficeIMO.Pdf;

namespace OfficeIMO.Tests;

public sealed class HtmlRenderRequestTests {
    private const string TallHtml = "<style>html,body{margin:0}.block{height:700px;background:#336699}</style><div class='block'>Tall</div>";

    [Fact]
    public async Task ConcurrentRendersShareInstalledFontsWithoutChangingOutput() {
        const string html = "<style>body{font-family:Arial,sans-serif}h1{font-weight:700}em{font-style:italic}</style>"
            + "<h1>Quarterly review</h1><p>Plain text with <em>emphasis</em>, numbers 12345 and a minus \u2212 sign.</p>";
        static byte[] Render(string source) {
            using OfficeIMO.Pdf.PdfDocument pdf = HtmlConversionDocument.Parse(source).ToPdf();
            return pdf.ToBytes();
        }

        byte[] expected = Render(html);
        byte[][] rendered = await Task.WhenAll(Enumerable.Range(0, 8).Select(_ => Task.Run(() => Render(html))));

        Assert.All(rendered, output => Assert.Equal(expected, output));
    }

    [Fact]
    public void ChangingAConvertedDocumentReachesItsSavedOutput() {
        using OfficeIMO.Pdf.PdfDocument unchanged = HtmlConversionDocument.Parse("<p>Body</p>").ToPdf();
        int originalPages = OfficeIMO.Pdf.PdfDocument.Load(new MemoryStream(unchanged.ToBytes())).Pages.Count;

        using OfficeIMO.Pdf.PdfDocument changed = HtmlConversionDocument.Parse("<p>Body</p>").ToPdf();
        changed.UpdateProperties(new PdfDocumentProperties { Title = "Changed after conversion" });
        changed.Compose(compose => compose.Page(page => page.Content(content => content.Paragraph(text => text.AddText("Added")))));

        OfficeIMO.Pdf.PdfDocument saved = OfficeIMO.Pdf.PdfDocument.Load(new MemoryStream(changed.ToBytes()));
        Assert.Equal("Changed after conversion", saved.Inspect().Properties.Title);
        Assert.Equal(originalPages + 1, saved.Pages.Count);
    }

    [Fact]
    public void BuiltInProfilesExposeStableUniqueAxisContracts() {
        Assert.Equal(6, HtmlRenderProfileContracts.All.Count);
        Assert.Equal(6, HtmlRenderProfileContracts.All.Select(item => item.Id).Distinct(StringComparer.Ordinal).Count());

        HtmlRenderProfileContract print = HtmlRenderProfileContracts.Get(HtmlRenderIntentProfile.PrintPaged);
        Assert.Equal("print-paged-v1", print.Id);
        Assert.Equal(HtmlCssMediaContext.Print, print.CssMedia);
        Assert.Equal(HtmlRenderLayoutSurface.Paged, print.Surface);
        Assert.Equal(HtmlRenderPaginationPolicy.FragmentedReflow, print.Pagination);
        Assert.Equal(HtmlCapabilityCoverage.Qualified, print.Coverage);
        Assert.Equal(HtmlCapabilityPromotionState.StableDefault, print.Promotion);
        Assert.Contains(HtmlRenderEncoder.Pdf, print.Encoders);
        Assert.Contains(HtmlCapabilityEvidenceIds.H4PagedRepresentative, print.EvidenceIds);
        Assert.Contains(HtmlCapabilityEvidenceIds.H4PagedAdvancedHeldOut, print.EvidenceIds);

        HtmlRenderProfileContract screenSnapshotPaged = HtmlRenderProfileContracts.Get(HtmlRenderIntentProfile.ScreenSnapshotPaged);
        Assert.Equal(HtmlCapabilityCoverage.Qualified, screenSnapshotPaged.Coverage);
        Assert.Equal(HtmlCapabilityPromotionState.QualifiedOptIn, screenSnapshotPaged.Promotion);
        Assert.Contains(HtmlCapabilityEvidenceIds.H4ScreenAdvancedHeldOut, screenSnapshotPaged.EvidenceIds);

        HtmlRenderProfileContract screenPaged = HtmlRenderProfileContracts.Get(HtmlRenderIntentProfile.ScreenMediaPaged);
        Assert.Equal(HtmlCssMediaContext.Screen, screenPaged.CssMedia);
        Assert.Equal(HtmlCapabilityCoverage.Unqualified, screenPaged.Coverage);
        Assert.Equal(HtmlCapabilityPromotionState.ExperimentalOptIn, screenPaged.Promotion);
    }

    [Fact]
    public void RequestSnapshotsOptionsAndKeepsEncoderIndependentFromLayout() {
        var source = new HtmlRenderOptions { ViewportWidth = 480D, ViewportHeight = 320D };
        HtmlRenderRequest request = HtmlRenderRequest.Create(
            HtmlRenderIntentProfile.ScreenViewport, HtmlRenderEncoder.Png, HtmlPdfExportOptions.ForImageExport(source),
            HtmlRenderDocumentState.EditedSnapshot);
        source.ViewportWidth = 999D;

        Assert.Equal(480D, request.Options.ViewportWidth);
        Assert.Equal(320D, request.Options.ViewportHeight);
        Assert.Equal(HtmlRenderDocumentState.EditedSnapshot, request.DocumentState);
        Assert.Equal(HtmlCssMediaContext.Screen, request.CssMedia);
        Assert.Equal(HtmlRenderLayoutSurface.Viewport, request.Surface);
        Assert.Equal(HtmlRenderPaginationPolicy.None, request.Pagination);
        Assert.Equal(HtmlRenderEncoder.Png, request.Encoder);

        HtmlRenderRequest svg = request.WithEncoder(HtmlRenderEncoder.Svg);
        Assert.Equal(request.ProfileId, svg.ProfileId);
        Assert.Equal(request.Surface, svg.Surface);
        Assert.Equal(request.Pagination, svg.Pagination);
        Assert.Empty(HtmlRenderProfileContracts.Validate());
    }

    [Fact]
    public void ScreenViewportClipsWhileScreenFullPageRetainsContentHeight() {
        var options = new HtmlRenderOptions {
            ViewportWidth = 384D,
            ViewportHeight = 120D,
            Margins = HtmlRenderMargins.All(0D)
        };
        HtmlConversionDocument source = HtmlConversionDocument.Parse(TallHtml);

        HtmlRenderResult viewport = HtmlRenderEngine.Render(source,
            HtmlRenderRequest.Create(HtmlRenderIntentProfile.ScreenViewport, HtmlRenderEncoder.DisplayList, options));
        HtmlRenderResult fullPage = HtmlRenderEngine.Render(source,
            HtmlRenderRequest.Create(HtmlRenderIntentProfile.ScreenFullPage, HtmlRenderEncoder.DisplayList, options));

        Assert.Single(viewport.Document.Pages);
        Assert.Equal(120D, viewport.Document.Pages[0].Height);
        HtmlRenderClipGroup viewportClip = Assert.IsType<HtmlRenderClipGroup>(
            Assert.Single(viewport.Document.Pages[0].Scene));
        Assert.Equal(120D, viewportClip.ClipHeight);
        Assert.True(viewport.Surfaces[0].IsClipped);
        Assert.Equal(options.Scale, viewport.RequestedScale);
        Assert.Equal(options.BackgroundColor, viewport.BackgroundColor);
        Assert.Contains(HtmlCapabilityProviderIds.OfficeIMOHtml, viewport.DeclaredProviderIds);
        Assert.True(fullPage.Document.Pages[0].Height >= 700D);
        Assert.False(fullPage.Surfaces[0].IsClipped);
    }

    [Fact]
    public void ScreenFullPageAppliesBodyMarginPaddingAndWidthToTheRootFormattingBox() {
        const string html = "<body style='margin:8px;padding:12px;width:180px'><div style='height:10px;background:#336699'>Root box</div></body>";
        var options = new HtmlRenderOptions { SystemFontFallback = false,
            ViewportWidth = 320D,
            ViewportHeight = 120D,
            Margins = HtmlRenderMargins.All(0D)
        };

        HtmlRenderResult result = HtmlRenderEngine.Render(
            HtmlConversionDocument.Parse(html),
            HtmlRenderRequest.Create(HtmlRenderIntentProfile.ScreenFullPage, HtmlRenderEncoder.DisplayList, options));

        HtmlRenderText text = Assert.Single(result.Document.Pages[0].Visuals.OfType<HtmlRenderText>());
        Assert.Equal(20D, text.X, 3);
        Assert.Equal(20D, text.Y, 3);
        HtmlRenderShape box = Assert.Single(result.Document.Pages[0].Visuals.OfType<HtmlRenderShape>(),
            shape => string.Equals(shape.Source, "div", StringComparison.Ordinal));
        Assert.Equal(20D, box.X, 3);
        Assert.Equal(180D, box.Width, 3);
    }

    [Fact]
    public void ScreenFullPageGrowsToHorizontalScrollContentWhileViewportRemainsBounded() {
        const string html = "<style>html,body{margin:0}</style><div style='width:500px;height:20px;background:#336699'>Wide</div>";
        var options = new HtmlRenderOptions {
            ViewportWidth = 320D,
            ViewportHeight = 120D,
            Margins = HtmlRenderMargins.All(0D)
        };
        HtmlConversionDocument source = HtmlConversionDocument.Parse(html);

        HtmlRenderResult fullPage = HtmlRenderEngine.Render(source,
            HtmlRenderRequest.Create(HtmlRenderIntentProfile.ScreenFullPage, HtmlRenderEncoder.DisplayList, options));
        HtmlRenderResult viewport = HtmlRenderEngine.Render(source,
            HtmlRenderRequest.Create(HtmlRenderIntentProfile.ScreenViewport, HtmlRenderEncoder.DisplayList, options));

        Assert.Equal(500D, fullPage.Document.Pages[0].Width, 3);
        Assert.Equal(320D, viewport.Document.Pages[0].Width, 3);
        Assert.True(viewport.Surfaces[0].IsClipped);
    }

    [Fact]
    public void ScreenFullPageUsesDeclaredTableWidthAsItsBorderBoxAndIncludesBodyMargin() {
        const string html = "<body style='margin:8px'><table style='width:760px;border:2px solid #fff;background:#eee'><tr><td>Legacy</td></tr></table></body>";
        var options = new HtmlRenderOptions {
            ViewportWidth = 640D,
            ViewportHeight = 120D,
            Margins = HtmlRenderMargins.All(0D)
        };

        HtmlRenderResult result = HtmlRenderEngine.Render(
            HtmlConversionDocument.Parse(html),
            HtmlRenderRequest.Create(HtmlRenderIntentProfile.ScreenFullPage, HtmlRenderEncoder.DisplayList, options));

        Assert.Equal(768D, result.Document.Pages[0].Width, 3);
        HtmlRenderShape[] table = result.Document.Pages[0].Visuals.OfType<HtmlRenderShape>()
            .Where(shape => string.Equals(shape.Source, "table", StringComparison.Ordinal))
            .ToArray();
        Assert.NotEmpty(table);
        Assert.All(table, shape => {
            Assert.Equal(8D, shape.X, 3);
            Assert.Equal(760D, shape.Width, 3);
        });
    }

    [Fact]
    public void PrintPagedClipsHorizontalBodyOverflowToThePageCanvas() {
        const string html = "<style>html,body{margin:0}</style><div style='width:500px;height:20px;background:#336699'>Wide PDF</div>";
        var options = new HtmlPdfExportOptions {
            PageSize = new OfficePageSize(global::OfficeIMO.OfficeLength.Inches(3D), global::OfficeIMO.OfficeLength.Inches(2D)),
            Margins = HtmlRenderMargins.All(0D),
            HonorCssPageRules = false
        };

        byte[] pdf = HtmlConversionDocument.Parse(html).RenderPdf(
            HtmlRenderRequest.Create(HtmlRenderIntentProfile.PrintPaged, HtmlRenderEncoder.Pdf, options)).Value.ToBytes();

        OfficeIMO.Pdf.PdfDocumentInfo info = OfficeIMO.Pdf.PdfInspector.Inspect(pdf);
        Assert.Equal(1, info.PageCount);
        Assert.Equal(216D, info.Pages[0].Width, 2);
        Assert.Equal(144D, info.Pages[0].Height, 2);
    }

    [Fact]
    public void CssMediaIsIndependentFromPagedReflow() {
        const string html = "<style>.target{color:#0000ff}@media screen{.target{color:#ff0000}}@media print{.target{color:#008000}}</style><p class='target'>Media</p>";
        var options = new HtmlRenderOptions {
            PageSize = new OfficePageSize(global::OfficeIMO.OfficeLength.Inches(4D), global::OfficeIMO.OfficeLength.Inches(3D)),
            Margins = HtmlRenderMargins.All(0D),
            HonorCssPageRules = false
        };
        HtmlConversionDocument source = HtmlConversionDocument.Parse(html);

        HtmlRenderResult screen = HtmlRenderEngine.Render(source,
            HtmlRenderRequest.Create(HtmlRenderIntentProfile.ScreenMediaPaged, HtmlRenderEncoder.DisplayList, options));
        HtmlRenderResult print = HtmlRenderEngine.Render(source,
            HtmlRenderRequest.Create(HtmlRenderIntentProfile.PrintPaged, HtmlRenderEncoder.DisplayList, options));

        HtmlRenderText screenText = Assert.Single(screen.Document.Pages[0].Visuals.OfType<HtmlRenderText>(), item => item.Text == "Media");
        HtmlRenderText printText = Assert.Single(print.Document.Pages[0].Visuals.OfType<HtmlRenderText>(), item => item.Text == "Media");
        Assert.Equal(OfficeColor.Red, screenText.Color);
        Assert.Equal(OfficeColor.FromRgb(0, 128, 0), printText.Color);
        Assert.Equal(HtmlRenderMode.Paged, screen.Document.Mode);
        Assert.Equal(HtmlRenderMode.Paged, print.Document.Mode);
    }

    [Fact]
    public void PageRulesUseTheRequestsCssMedia() {
        const string html = """
            <style media="screen">@page { size: 4in 2in; margin: 0 }</style>
            <style>@media print { @page { size: 4in 3in; margin: 0 } }</style>
            <p>Media page</p>
            """;
        HtmlConversionDocument source = HtmlConversionDocument.Parse(html);
        var options = new HtmlRenderOptions { HonorCssPageRules = true, Margins = HtmlRenderMargins.All(0D) };

        HtmlRenderResult screen = HtmlRenderEngine.Render(source,
            HtmlRenderRequest.Create(HtmlRenderIntentProfile.ScreenMediaPaged, options: options));
        HtmlRenderResult print = HtmlRenderEngine.Render(source,
            HtmlRenderRequest.Create(HtmlRenderIntentProfile.PrintPaged, options: options));

        Assert.Equal(192D, screen.Document.Pages[0].Height);
        Assert.Equal(288D, print.Document.Pages[0].Height);
    }

    [Fact]
    public void PdfOptionsSelectTheProfileAndPageSetOfTheConversion() {
        const string html = """
            <style media="screen">@page { size: 4in 2in; margin: 0 }</style>
            <style>@media print { @page { size: 4in 3in; margin: 0 } }</style>
            <p style="break-after:page">First</p><p style="break-after:page">Second</p><p>Third</p>
            """;
        HtmlConversionDocument source = HtmlConversionDocument.Parse(html);

        using PdfDocument print = source.ToPdf(new HtmlPdfExportOptions());
        using PdfDocument screen = source.ToPdf(new HtmlPdfExportOptions {
            Profile = HtmlRenderIntentProfile.ScreenMediaPaged,
            PageSet = HtmlRenderPageSet.Page(1)
        });

        PdfDocumentInfo printInfo = PdfInspector.Inspect(print.ToBytes());
        PdfDocumentInfo screenInfo = PdfInspector.Inspect(screen.ToBytes());
        Assert.Equal(3, printInfo.PageCount);
        Assert.Equal(216D, printInfo.Pages[0].Height, 3);
        Assert.Equal(1, screenInfo.PageCount);
        Assert.Equal(144D, screenInfo.Pages[0].Height, 3);
        Assert.Contains("Second", PdfReadDocument.Open(screen.ToBytes()).ExtractText());
    }

    [Fact]
    public void ASingleImageRejectsAPageSetOfSeveralPages() {
        HtmlConversionDocument source = HtmlConversionDocument.Parse(
            "<p style=\"break-after:page\">First</p><p>Second</p>");
        var options = new HtmlPdfExportOptions { PageSet = HtmlRenderPageSet.All() };

        ArgumentException error = Assert.Throws<ArgumentException>(() => source.ToImage(options.WithFormat(OfficeImageExportFormat.Png)));
        Assert.Equal(nameof(HtmlRenderOptions.PageSet), error.ParamName);
        Assert.NotEmpty(source.ToImage(new HtmlPdfExportOptions { PageSet = HtmlRenderPageSet.Page(1) }.WithFormat(OfficeImageExportFormat.Png)).Bytes);
    }

    [Fact]
    public void RequestAxesCanBeOverriddenWithoutClaimingNamedProfileQualification() {
        HtmlRenderRequest custom = HtmlRenderRequest.Create(HtmlRenderIntentProfile.PrintPaged)
            .WithCssMedia(HtmlCssMediaContext.Screen);

        Assert.Equal(HtmlCssMediaContext.Screen, custom.CssMedia);
        Assert.False(custom.MatchesNamedProfile);
        Assert.Equal(HtmlCapabilityCoverage.Unqualified, custom.Coverage);
        HtmlRenderRequest continuous = custom.WithAxes(
            HtmlCssMediaContext.Screen,
            HtmlRenderLayoutSurface.Continuous,
            HtmlRenderPaginationPolicy.None);
        Assert.Equal(HtmlRenderLayoutSurface.Continuous, continuous.Surface);
        Assert.Equal(HtmlRenderPaginationPolicy.None, continuous.Pagination);
        HtmlRenderResult result = HtmlRenderEngine.Render(
            HtmlConversionDocument.Parse("<p>Custom axes</p>"), continuous);
        Assert.Equal(HtmlCapabilityCoverage.Unqualified, result.Coverage);
        Assert.Empty(result.DeclaredProviderIds);
        Assert.Throws<NotSupportedException>(() => custom.WithLayoutSurface(HtmlRenderLayoutSurface.Continuous));
        Assert.Throws<NotSupportedException>(() => custom.WithPagination(HtmlRenderPaginationPolicy.ElementAwarePlacement));
    }

    [Fact]
    public void ScreenSnapshotPagedSlicesOneCompletedScreenLayout() {
        var options = new HtmlRenderOptions {
            ViewportWidth = 384D,
            PageSize = new OfficePageSize(global::OfficeIMO.OfficeLength.Inches(4D), global::OfficeIMO.OfficeLength.Inches(3D)),
            Margins = HtmlRenderMargins.All(0D),
            HonorCssPageRules = false
        };
        HtmlRenderRequest request = HtmlRenderRequest.Create(
            HtmlRenderIntentProfile.ScreenSnapshotPaged, HtmlRenderEncoder.DisplayList, options);

        HtmlRenderResult result = HtmlRenderEngine.Render(HtmlConversionDocument.Parse(TallHtml), request);

        Assert.Equal(3, result.Document.Pages.Count);
        Assert.Equal(new[] { 0D, 288D, 576D }, result.Surfaces.Select(item => item.SourceOffsetY).ToArray());
        Assert.All(result.Document.Pages, page => {
            Assert.Equal(384D, page.Width);
            Assert.Equal(288D, page.Height);
        });
        Assert.All(result.Surfaces, surface => Assert.True(surface.IsClipped));
    }

    [Fact]
    public void SnapshotProjectionDoesNotRepeatLogicalTextAcrossSlices() {
        const string html = "<style>html,body{margin:0}p{height:280px;margin:0}</style>"
            + "<p>First marker</p><p>Second marker</p><p>Third marker</p>";
        var options = new HtmlRenderOptions {
            ViewportWidth = 384D,
            PageSize = new OfficePageSize(global::OfficeIMO.OfficeLength.Inches(4D), global::OfficeIMO.OfficeLength.Inches(3D)),
            Margins = HtmlRenderMargins.All(0D),
            HonorCssPageRules = false
        };
        HtmlConversionDocument source = HtmlConversionDocument.Parse(html);
        HtmlRenderResult continuous = HtmlRenderEngine.Render(source,
            HtmlRenderRequest.Create(HtmlRenderIntentProfile.ScreenFullPage, options: options));
        HtmlRenderRequest request = HtmlRenderRequest.Create(
            HtmlRenderIntentProfile.ScreenSnapshotPaged, HtmlRenderEncoder.Pdf, options);

        HtmlPdfRenderRequestResult result = source.RenderPdf(request);
        string retainedText = result.RenderResult.Document.Text;
        string pdfText = OfficeIMO.Pdf.PdfReadDocument.Open(result.Value.ToBytes()).ExtractText();

        foreach (string marker in new[] { "First marker", "Second marker", "Third marker" }) {
            int baselineCount = CountOccurrences(continuous.Document.Text, marker);
            Assert.True(baselineCount > 0);
            Assert.Equal(baselineCount, CountOccurrences(retainedText, marker));
            Assert.Equal(baselineCount, CountOccurrences(pdfText, marker));
        }
    }

    [Fact]
    public void SnapshotSelectionProjectsOnlyTheRequestedSliceWithinItsWorkBudget() {
        const string html = "<style>html,body{margin:0}p{height:280px;margin:0}</style>"
            + "<p>First</p><p>Second</p><p>Third</p>";
        var options = new HtmlRenderOptions {
            ViewportWidth = 384D,
            PageSize = new OfficePageSize(global::OfficeIMO.OfficeLength.Inches(4D), global::OfficeIMO.OfficeLength.Inches(3D)),
            Margins = HtmlRenderMargins.All(0D),
            HonorCssPageRules = false,
            MaxProjectedVisuals = 20
        };
        HtmlRenderRequest request = HtmlRenderRequest.Create(
                HtmlRenderIntentProfile.ScreenSnapshotPaged, HtmlRenderEncoder.DisplayList, options)
            .WithPageSet(HtmlRenderPageSet.Page(2));

        HtmlRenderResult result = HtmlRenderEngine.Render(HtmlConversionDocument.Parse(html), request);

        Assert.Single(result.Document.Pages);
        Assert.Equal(576D, result.Surfaces[0].SourceOffsetY);
        Assert.DoesNotContain("First", result.Document.Text, StringComparison.Ordinal);
        Assert.Contains("Third", result.Document.Text, StringComparison.Ordinal);
    }

    [Fact]
    public void ProjectionWorkAndStitchedSurfaceBoundsFailClosed() {
        var projectionOptions = new HtmlRenderOptions {
            ViewportWidth = 384D,
            PageSize = new OfficePageSize(global::OfficeIMO.OfficeLength.Inches(4D), global::OfficeIMO.OfficeLength.Inches(3D)),
            Margins = HtmlRenderMargins.All(0D),
            HonorCssPageRules = false,
            MaxProjectedVisuals = 1
        };
        HtmlConversionDocument source = HtmlConversionDocument.Parse(TallHtml);
        HtmlRenderRequest snapshot = HtmlRenderRequest.Create(
            HtmlRenderIntentProfile.ScreenSnapshotPaged, options: projectionOptions);
        Assert.Throws<OfficeIMO.OfficeLimitExceededException>(() => HtmlRenderEngine.Render(source, snapshot));

        var surfaceOptions = new HtmlRenderOptions {
            PageSize = new OfficePageSize(global::OfficeIMO.OfficeLength.Inches(4D), global::OfficeIMO.OfficeLength.Inches(3D)),
            Margins = HtmlRenderMargins.All(0D),
            HonorCssPageRules = false,
            MaxSurfaceHeight = 500
        };
        HtmlRenderRequest stitched = HtmlRenderRequest.Create(
                HtmlRenderIntentProfile.PrintPaged, HtmlRenderEncoder.Png, HtmlPdfExportOptions.ForImageExport(surfaceOptions))
            .WithPageSet(HtmlRenderPageSet.Stitched());
        Assert.Throws<OfficeIMO.OfficeLimitExceededException>(() => HtmlRenderEngine.Render(source, stitched));
    }

    [Fact]
    public void PageSelectionAndStitchingAreResolvedBeforeEncoding() {
        var options = new HtmlRenderOptions {
            PageSize = new OfficePageSize(global::OfficeIMO.OfficeLength.Inches(4D), global::OfficeIMO.OfficeLength.Inches(3D)),
            Margins = HtmlRenderMargins.All(0D),
            HonorCssPageRules = false
        };
        HtmlConversionDocument source = HtmlConversionDocument.Parse(TallHtml);

        HtmlRenderRequest selectedRequest = HtmlRenderRequest.Create(
                HtmlRenderIntentProfile.PrintPaged, HtmlRenderEncoder.Svg, HtmlPdfExportOptions.ForImageExport(options))
            .WithPageSet(HtmlRenderPageSet.Page(1));
        HtmlRenderResult selected = HtmlRenderEngine.Render(source, selectedRequest);
        Assert.Single(selected.Document.Pages);
        Assert.Equal(2, selected.Surfaces[0].SourcePageNumber);

        HtmlRenderRequest stitchedRequest = HtmlRenderRequest.Create(
                HtmlRenderIntentProfile.PrintPaged, HtmlRenderEncoder.Png, HtmlPdfExportOptions.ForImageExport(options))
            .WithPageSet(HtmlRenderPageSet.Stitched());
        HtmlRenderResult stitched = HtmlRenderEngine.Render(source, stitchedRequest);
        Assert.Single(stitched.Document.Pages);
        Assert.Equal(HtmlRenderMode.Continuous, stitched.Document.Mode);
        Assert.Equal(864D, stitched.Document.Pages[0].Height);
        Assert.True(stitched.Surfaces[0].IsClipped);
        Assert.Equal(3, stitched.Surfaces[0].SourcePlacements.Count);
        Assert.Equal(new[] { 0D, 288D, 576D },
            stitched.Surfaces[0].SourcePlacements.Select(item => item.OutputOffsetY).ToArray());
    }

    [Fact]
    public async Task ExplicitImageRequestAndOptionsUseTheSameSceneAndEncoder() {
        var options = new HtmlRenderOptions {
            Mode = HtmlRenderMode.Continuous,
            ViewportWidth = 320D,
            ViewportHeight = 180D,
            Margins = HtmlRenderMargins.All(0D)
        };
        HtmlConversionDocument source = HtmlConversionDocument.Parse("<p style='color:#336699'>Shared output</p>");
        OfficeImageExportResult legacy = source.ToImage(options.WithFormat(OfficeImageExportFormat.Png));

        options.Format = OfficeImageExportFormat.Svg;
        var reports = new List<OfficeConversionReport>();
        options.OnReport = reports.Add;
        HtmlRenderRequest request = HtmlRenderRequest.Create(
            HtmlRenderIntentProfile.ScreenFullPage, HtmlRenderEncoder.Png, options);
        OfficeImageExportResult explicitResult = Assert.Single(source.RenderImages(request));

        var converted = await source.RenderImagesAsync(request);

        Assert.Equal("Png", Assert.Single(reports).Target);
        Assert.Equal("Png", converted.Report.Target);
        Assert.Equal("HTML", converted.Report.Source);
        Assert.Equal(legacy.Bytes, Assert.Single(converted.Value).Bytes);
        Assert.Equal(legacy.Width, explicitResult.Width);
        Assert.Equal(legacy.Height, explicitResult.Height);
        Assert.Equal(legacy.Bytes, explicitResult.Bytes);
    }

    [Fact]
    public void ExplicitPdfRequestCanSelectScreenMediaOrFrozenScreenSlicing() {
        const string html = "<style>html,body{margin:0}.content{height:700px}@media print{.content{height:100px}}</style><div class='content'>PDF</div>";
        var options = new HtmlPdfExportOptions {
            PageSize = new OfficePageSize(global::OfficeIMO.OfficeLength.Inches(4D), global::OfficeIMO.OfficeLength.Inches(3D)),
            ViewportWidth = 384D,
            Margins = HtmlRenderMargins.All(0D),
            HonorCssPageRules = false
        };
        HtmlConversionDocument source = HtmlConversionDocument.Parse(html);

        byte[] print = source.RenderPdf(HtmlRenderRequest.Create(
            HtmlRenderIntentProfile.PrintPaged, HtmlRenderEncoder.Pdf, options)).Value.ToBytes();
        byte[] screenPaged = source.RenderPdf(HtmlRenderRequest.Create(
            HtmlRenderIntentProfile.ScreenMediaPaged, HtmlRenderEncoder.Pdf, options)).Value.ToBytes();
        HtmlPdfRenderRequestResult snapshotResult = source.RenderPdf(HtmlRenderRequest.Create(
            HtmlRenderIntentProfile.ScreenSnapshotPaged, HtmlRenderEncoder.Pdf, options));
        byte[] snapshotPaged = snapshotResult.Value.ToBytes();

        Assert.Equal(1, OfficeIMO.Pdf.PdfInspector.Inspect(print).PageCount);
        Assert.Equal(3, OfficeIMO.Pdf.PdfInspector.Inspect(screenPaged).PageCount);
        Assert.Equal(3, OfficeIMO.Pdf.PdfInspector.Inspect(snapshotPaged).PageCount);
        Assert.Equal(HtmlRenderPaginationPolicy.FixedCanvasSlicing,
            snapshotResult.RenderResult.Request.Pagination);
        Assert.Equal(new[] { 0D, 288D, 576D },
            snapshotResult.RenderResult.Surfaces.Select(surface => surface.SourceOffsetY).ToArray());
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public async Task DirectPdfByteEntryPointsKeepSerializationInsideTheRenderDeadline(bool useExplicitAsyncRequest) {
        HtmlConversionDocument source = HtmlConversionDocument.Parse("<p>Serialization deadline</p>");
        // Warm system-font discovery and leave rendering a generous setup window so
        // the observed timeout occurs during serialization, including on a busy CI host.
        // The provider deliberately exceeds that deadline; this is a cancellation contract,
        // not a rendering performance budget.
        _ = source.ToPdf().ToBytes();
        var timeout = TimeSpan.FromSeconds(5D);
        var provider = new SlowFirstEncryptionProvider(timeout + TimeSpan.FromMilliseconds(300D));
        var options = new HtmlPdfExportOptions { RenderTimeout = timeout };
        options.PdfOptions.Encryption(new OfficeIMO.Pdf.PdfStandardEncryptionOptions("open") {
            OwnerPassword = "owner",
            Algorithm = OfficeIMO.Pdf.PdfStandardEncryptionAlgorithm.Aes128,
            AesCryptographyProvider = provider
        });
        OfficeImageExportTimeoutException exception;
        if (useExplicitAsyncRequest) {
            HtmlRenderRequest request = HtmlRenderRequest.Create(
                HtmlRenderIntentProfile.PrintPaged, HtmlRenderEncoder.Pdf, options);
            exception = await Assert.ThrowsAsync<OfficeImageExportTimeoutException>(
                async () => (await source.RenderPdfAsync(request)).Value.ToBytes());
        } else {
            exception = Assert.Throws<OfficeImageExportTimeoutException>(() => (source.ToPdf(options)).ToBytes());
        }

        Assert.Equal(timeout, exception.Timeout);
        Assert.True(provider.EncryptOperations > 0, "The deadline expired before serialization began.");
    }

    [Fact]
    public void ProfileRejectsUndeclaredEncoder() {
        Assert.Throws<NotSupportedException>(() => HtmlRenderRequest.Create(
            HtmlRenderIntentProfile.ContinuousVector, HtmlRenderEncoder.Pdf));
    }

    private static int CountOccurrences(string value, string marker) {
        int count = 0;
        int offset = 0;
        while ((offset = value.IndexOf(marker, offset, StringComparison.Ordinal)) >= 0) {
            count++;
            offset += marker.Length;
        }
        return count;
    }

    private sealed class SlowFirstEncryptionProvider : OfficeIMO.Security.IOfficeAesCryptographyProvider {
        private readonly TimeSpan _delay;
        private int _encryptOperations;

        internal SlowFirstEncryptionProvider(TimeSpan delay) {
            _delay = delay;
        }

        public string Name => "HTML serialization deadline test AES";

        internal int EncryptOperations => _encryptOperations;

        public byte[] EncryptCbc(
            byte[] key,
            byte[] initializationVector,
            byte[] plaintext,
            OfficeIMO.Security.OfficeAesPadding padding) {
            if (Interlocked.Increment(ref _encryptOperations) == 1) {
                Thread.Sleep(_delay);
            }
            return OfficeIMO.Security.OfficeManagedAesCryptographyProvider.Default.EncryptCbc(
                key, initializationVector, plaintext, padding);
        }

        public byte[] DecryptCbc(
            byte[] key,
            byte[] initializationVector,
            byte[] ciphertext,
            OfficeIMO.Security.OfficeAesPadding padding) =>
            OfficeIMO.Security.OfficeManagedAesCryptographyProvider.Default.DecryptCbc(
                key, initializationVector, ciphertext, padding);
    }
}
