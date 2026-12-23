using System.Text;
using OfficeIMO.Drawing;
using OfficeIMO.Html;
using OfficeIMO.Html.Pdf;
using OfficeIMO.Tests.Pdf;
using Xunit;

namespace OfficeIMO.Tests;

public sealed partial class HtmlRenderingTests {
    [Fact]
    public async Task HtmlRender_HiddenInlineStyleImageDoesNotReportVisibleLoss() {
        const string html = "<div style='display:none;background-image:url(https://assets.example.test/hidden.png)'>Hidden</div>"
            + "<p>Visible text</p>";
        var options = new HtmlRenderOptions {
            ResourceResolver = (request, cancellationToken) => Task.FromResult<HtmlResolvedResource?>(null),
            LossPolicy = OfficeLossPolicy.Fail
        };

        options.Fonts.Add("Arial", OfficeIMO.TestAssets.ManagedTextShapingTestAssets.CreateFontWithDistinctGlyphs(
            Enumerable.Range(32, 95).ToArray()));
        HtmlRenderDocument rendered = await HtmlRenderTestDriver.RenderAsync(html, options);

        Assert.False(rendered.HasLoss);
        Assert.Contains(rendered.NativeDiagnostics, diagnostic =>
            diagnostic.Code == HtmlRenderDiagnosticCodes.ResourceUnavailable
            && diagnostic.Source == "https://assets.example.test/hidden.png"
            && diagnostic.Severity == OfficeDiagnosticSeverity.Information
            && diagnostic.LossKind == OfficeConversionLossKind.None);
    }

    [Fact]
    public async Task HtmlRender_UnusedMissingCssImageDoesNotFailNoLossPolicy() {
        const string html = "<link rel='stylesheet' href='https://assets.example.test/site.css'>"
            + "<p>Visible text</p>";
        const string stylesheet = ".unused { background-image: url('unused.png'); }";
        var options = new HtmlRenderOptions {
            ResourceResolver = (request, cancellationToken) => Task.FromResult<HtmlResolvedResource?>(
                request.Uri.AbsolutePath.EndsWith("site.css", StringComparison.Ordinal)
                    ? new HtmlResolvedResource(Encoding.UTF8.GetBytes(stylesheet), "text/css")
                    : null),
            LossPolicy = OfficeLossPolicy.Fail
        };

        options.Fonts.Add("Arial", OfficeIMO.TestAssets.ManagedTextShapingTestAssets.CreateFontWithDistinctGlyphs(
            Enumerable.Range(32, 95).ToArray()));
        HtmlRenderDocument rendered = await HtmlRenderTestDriver.RenderAsync(html, options);

        Assert.False(rendered.HasLoss);
        Assert.Contains(rendered.NativeDiagnostics, diagnostic =>
            diagnostic.Code == HtmlRenderDiagnosticCodes.ResourceUnavailable
            && diagnostic.Source == "unused.png"
            && diagnostic.Severity == OfficeDiagnosticSeverity.Information
            && diagnostic.LossKind == OfficeConversionLossKind.None);
    }

    [Theory]
    [InlineData(HtmlRenderEncoder.DisplayList)]
    [InlineData(HtmlRenderEncoder.Png)]
    [InlineData(HtmlRenderEncoder.Pdf)]
    public async Task HtmlRender_MissingCssImageOnlyReportsLossWhenPaintRequestsIt(HtmlRenderEncoder encoder) {
        const string stylesheet = ".unused { background-image: url('unused.png'); }"
            + ".used { background-image: url('used.png'); width: 20px; height: 20px; }";
        const string html = "<link rel='stylesheet' href='https://assets.example.test/site.css'>"
            + "<div class='used'>Visible</div>";
        var options = new HtmlRenderOptions {
            ResourceResolver = (request, cancellationToken) => Task.FromResult<HtmlResolvedResource?>(
                request.Uri.AbsolutePath.EndsWith("site.css", StringComparison.Ordinal)
                    ? new HtmlResolvedResource(Encoding.UTF8.GetBytes(stylesheet), "text/css")
                    : null),
            Margins = HtmlRenderMargins.All(0D)
        };

        HtmlRenderDocument rendered;
        if (encoder == HtmlRenderEncoder.DisplayList) rendered = await HtmlRenderTestDriver.RenderAsync(html, options);
        else {
            var pdfOptions = new HtmlPdfExportOptions(options);
            pdfOptions.ResourcePolicy.AllowRemoteResourceResolution = true;
            var document = HtmlConversionDocument.Parse(html);
            var request = HtmlRenderRequest.Create(HtmlRenderIntentProfile.PrintPaged, encoder, pdfOptions);
            rendered = encoder == HtmlRenderEncoder.Pdf
                ? (await document.RenderPdfAsync(request)).RenderResult.Document
                : (await HtmlRenderEngine.RenderAsync(document, request)).Document;
        }

        HtmlDiagnostic unused = Assert.Single(rendered.NativeDiagnostics, diagnostic =>
            diagnostic.Code == HtmlRenderDiagnosticCodes.ResourceUnavailable
            && diagnostic.Source == "unused.png");
        Assert.Equal(OfficeDiagnosticSeverity.Information, unused.Severity);
        Assert.Equal(OfficeConversionLossKind.None, unused.LossKind);

        HtmlDiagnostic used = Assert.Single(rendered.NativeDiagnostics, diagnostic =>
            diagnostic.Code == HtmlRenderDiagnosticCodes.ResourceUnavailable
            && diagnostic.Source == "used.png");
        Assert.Equal(OfficeDiagnosticSeverity.Warning, used.Severity);
        Assert.Equal(OfficeConversionLossKind.Omission, used.LossKind);
        Assert.Throws<HtmlConversionException>(() => rendered.ThrowIfLoss());
    }

    [Fact]
    public async Task HtmlRender_MissingCssImageUsesResolvedStylesheetUrlForLossAttribution() {
        const string html = "<link rel='stylesheet' href='https://assets.example.test/a/site.css'>"
            + "<link rel='stylesheet' href='https://assets.example.test/b/site.css'>"
            + "<div class='used'>Visible</div>";
        byte[] png = PdfPngTestImages.CreateRgbPng(2, 2);
        var options = new HtmlRenderOptions {
            ResourceResolver = (request, cancellationToken) => Task.FromResult<HtmlResolvedResource?>(
                request.Uri.AbsolutePath switch {
                    "/a/site.css" => new HtmlResolvedResource(
                        Encoding.UTF8.GetBytes(".used { background-image: url('logo.png'); width: 20px; height: 20px; }"), "text/css"),
                    "/b/site.css" => new HtmlResolvedResource(
                        Encoding.UTF8.GetBytes(".unused { background-image: url('logo.png'); }"), "text/css"),
                    "/a/logo.png" => new HtmlResolvedResource(png, "image/png"),
                    _ => null
                }),
            Margins = HtmlRenderMargins.All(0D)
        };

        HtmlRenderDocument rendered = await HtmlRenderTestDriver.RenderAsync(html, options);

        HtmlDiagnostic missing = Assert.Single(rendered.NativeDiagnostics, diagnostic =>
            diagnostic.Code == HtmlRenderDiagnosticCodes.ResourceUnavailable
            && diagnostic.Detail == "https://assets.example.test/b/logo.png");
        Assert.Equal(OfficeDiagnosticSeverity.Information, missing.Severity);
        Assert.Equal(OfficeConversionLossKind.None, missing.LossKind);
    }

    [Fact]
    public async Task HtmlRender_DoesNotTreatDocumentIconsAsVisibleImageLoss() {
        const string html = "<link rel='icon' href='https://assets.example.test/icon.png'>"
            + "<link rel='preload' as='image' href='https://assets.example.test/preload.png'>"
            + "<img src='https://assets.example.test/visible.png' width='2' height='2'>";
        HtmlResourceManifest generalManifest = HtmlResourcePipeline.BuildManifest(html);
        Assert.Contains(generalManifest.Resources, resource =>
            resource.ElementName == "link" && resource.Source.EndsWith("/icon.png", StringComparison.Ordinal));

        var requested = new List<string>();
        byte[] png = PdfPngTestImages.CreateRgbPng(2, 2);
        var options = new HtmlRenderOptions {
            ResourceResolver = (request, cancellationToken) => {
                requested.Add(request.Uri.AbsolutePath);
                return Task.FromResult<HtmlResolvedResource?>(new HtmlResolvedResource(png, "image/png"));
            },
            Margins = HtmlRenderMargins.All(0D)
        };

        HtmlRenderDocument rendered = await HtmlRenderTestDriver.RenderAsync(html, options);

        Assert.DoesNotContain("/icon.png", requested);
        Assert.Contains("/preload.png", requested);
        Assert.Contains("/visible.png", requested);
        Assert.DoesNotContain(rendered.NativeDiagnostics, diagnostic =>
            diagnostic.Code == HtmlRenderDiagnosticCodes.ResourceUnavailable
            && diagnostic.Source.EndsWith("/icon.png", StringComparison.Ordinal));
    }

    [Fact]
    public async Task HtmlResourceSession_AcceptsEmptyStylesheetAsResolvedResource() {
        HtmlConversionDocument source = HtmlConversionDocument.Parse(
            "<link rel='stylesheet' href='https://assets.example.test/empty.css'>");
        var options = new HtmlRenderOptions {
            ResourceResolver = (request, cancellationToken) => Task.FromResult<HtmlResolvedResource?>(
                new HtmlResolvedResource(Array.Empty<byte>(), "text/css"))
        };

        HtmlResourceSession session = await HtmlResourceSession.ResolveAsync(source.ResourceManifest, options);

        HtmlResourceSessionEntry entry = Assert.Single(session.Resources);
        Assert.Equal(0, entry.Length);
        Assert.Equal(0, session.AcceptedResourceBytes);
        Assert.Empty(session.Diagnostics);
    }

    [Fact]
    public async Task HtmlResourceSession_RejectsResolverFinalUriOutsideResourcePolicy() {
        HtmlConversionDocument source = HtmlConversionDocument.Parse(
            "<link rel='stylesheet' href='https://assets.example.test/site.css'>");
        HtmlUrlPolicy policy = HtmlUrlPolicy.CreateWebOnlyProfile();
        policy.ResolvedUrlTransform = value =>
            value.Contains("blocked.example.test", StringComparison.OrdinalIgnoreCase) ? null : value;
        var options = new HtmlRenderOptions {
            ResourceUrlPolicy = policy,
            ResourceResolver = (request, cancellationToken) => Task.FromResult<HtmlResolvedResource?>(
                new HtmlResolvedResource(
                    Encoding.UTF8.GetBytes("body{color:red}"),
                    "text/css",
                    new Uri("https://blocked.example.test/site.css")))
        };

        HtmlResourceSession session = await HtmlResourceSession.ResolveAsync(source.ResourceManifest, options);

        Assert.Empty(session.Resources);
        Assert.Equal(0, session.AcceptedResourceCount);
        Assert.Contains(session.Diagnostics, diagnostic =>
            diagnostic.Code == "stylesheet-resource-rejected-by-policy"
            && diagnostic.Detail == "https://blocked.example.test/site.css");
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public async Task HtmlResourceSession_OwnsDedupMimeBudgetsCacheAndDigestEvidence(bool asynchronous) {
        byte[] png = PdfPngTestImages.CreateRgbPng(2, 2);
        HtmlConversionDocument source = HtmlConversionDocument.Parse(
            "<img src='https://assets.example.test/chart.png'><img src='https://assets.example.test/chart.png'>");
        int requests = 0;
        var options = new HtmlRenderOptions {
            ResourceResolver = (request, cancellationToken) => {
                requests++;
                return Task.FromResult<HtmlResolvedResource?>(new HtmlResolvedResource(png, "image/png"));
            },
            MaxResourceBytes = 1024,
            MaxTotalResourceBytes = 2048,
            MaxResourceCount = 1,
            MaxResourceRequests = 2
        };

        options.SynchronousResourceResolver = (HtmlRenderResourceRequest request, CancellationToken cancellationToken, out HtmlResolvedResource? resource) => {
            requests++;
            resource = new HtmlResolvedResource(png, "image/png");
            return true;
        };
        HtmlResourceSession session = asynchronous
            ? await HtmlResourceSession.ResolveAsync(source.ResourceManifest, options)
            : HtmlResourceSession.Resolve(source.ResourceManifest, options);

        Assert.Equal(1, requests);
        Assert.Equal(1, session.ResolverRequestCount);
        Assert.Equal(1, session.AcceptedResourceCount);
        Assert.Empty(session.Diagnostics);
        Assert.Equal(png.Length, session.AcceptedResourceBytes);
        HtmlResourceSessionEntry entry = Assert.Single(session.Resources);
        Assert.Equal("https://assets.example.test/chart.png", entry.CanonicalSource);
        Assert.Equal("image/png", entry.ContentType);
        using (var sha = System.Security.Cryptography.SHA256.Create())
            Assert.Equal(BitConverter.ToString(sha.ComputeHash(png)).Replace("-", string.Empty).ToLowerInvariant(), entry.Sha256);
        Assert.True(session.TryGet("https://assets.example.test/chart.png", null, out HtmlResolvedResource cached));
        Assert.Equal(png, cached.Bytes);

        options.ResourceResolver = (request, cancellationToken) =>
            Task.FromResult<HtmlResolvedResource?>(new HtmlResolvedResource(new byte[] { 1, 2, 3 }, "text/plain"));
        HtmlResourceSession rejected = await HtmlResourceSession.ResolveAsync(source.ResourceManifest, options);
        Assert.Empty(rejected.Resources);
        Assert.Contains(rejected.Diagnostics, diagnostic => diagnostic.Code == HtmlRenderDiagnosticCodes.ResourceContentTypeRejected);
    }

    [Fact]
    public async Task HtmlResourceSession_DeduplicatesConcurrentAliasesByRedirectedFinalUri() {
        byte[] png = PdfPngTestImages.CreateRgbPng(2, 2);
        HtmlConversionDocument source = HtmlConversionDocument.Parse(
            "<img src='https://assets.example.test/a.png'>" +
            "<img src='https://assets.example.test/b.png'>" +
            "<img src='https://assets.example.test/c.png'>");
        var options = new HtmlRenderOptions {
            MaxConcurrentResourceLoads = 3,
            MaxResourceBytes = png.Length,
            MaxResourceCount = 2,
            MaxResourceRequests = 3,
            MaxTotalResourceBytes = png.Length * 2L,
            ResourceResolver = (request, cancellationToken) => {
                Uri finalUri = request.Uri.AbsolutePath == "/c.png"
                    ? request.Uri
                    : new Uri("https://cdn.example.test/shared.png");
                return Task.FromResult<HtmlResolvedResource?>(
                    new HtmlResolvedResource(png, "image/png", finalUri));
            }
        };

        HtmlResourceSession session = await HtmlResourceSession.ResolveAsync(source.ResourceManifest, options);

        Assert.Equal(2, session.AcceptedResourceCount);
        Assert.Equal(png.Length * 2L, session.AcceptedResourceBytes);
        Assert.Equal(2, session.Resources.Count);
        Assert.DoesNotContain(session.Diagnostics, diagnostic =>
            diagnostic.Code == HtmlRenderDiagnosticCodes.ResourceCountLimitExceeded);
        Assert.True(session.TryGet("https://assets.example.test/a.png", null, out HtmlResolvedResource first));
        Assert.True(session.TryGet("https://assets.example.test/b.png", null, out HtmlResolvedResource second));
        Assert.Same(first, second);
        Assert.Contains(session.Resources, entry =>
            entry.CanonicalSource == "https://cdn.example.test/shared.png");
        Assert.Contains(session.Resources, entry =>
            entry.CanonicalSource == "https://assets.example.test/c.png");
    }

    [Fact]
    public async Task HtmlRender_ResolvesResourcesConcurrentlyWithinTheConfiguredBound() {
        int active = 0;
        int maximumActive = 0;
        int calls = 0;
        byte[] png = PdfPngTestImages.CreateRgbPng(2, 2);
        var options = new HtmlRenderOptions {
            MaxConcurrentResourceLoads = 2,
            ResourceResolver = async (request, cancellationToken) => {
                Interlocked.Increment(ref calls);
                int current = Interlocked.Increment(ref active);
                int observed;
                do {
                    observed = maximumActive;
                    if (observed >= current) break;
                } while (Interlocked.CompareExchange(ref maximumActive, current, observed) != observed);
                await Task.Delay(30, cancellationToken);
                Interlocked.Decrement(ref active);
                return new HtmlResolvedResource(png, "image/png");
            },
            ViewportWidth = 120D,
            Margins = HtmlRenderMargins.All(0D)
        };

        await HtmlRenderTestDriver.RenderAsync(
            string.Concat(Enumerable.Range(1, 4).Select(index => "<img src='https://assets.example.test/" + index + ".png' width='2' height='2'>")),
            options);

        Assert.Equal(4, calls);
        Assert.InRange(maximumActive, 2, options.MaxConcurrentResourceLoads);
    }

    [Fact]
    public async Task HtmlRenderAsync_UsesSharedOperationDeadlineAcrossResourceAndLayoutStages() {
        var timeout = TimeSpan.FromMilliseconds(25D);
        var options = new HtmlRenderOptions {
            RenderTimeout = timeout,
            ResourceTimeout = TimeSpan.FromMinutes(1D),
            ResourceResolver = async (request, cancellationToken) => {
                await Task.Delay(Timeout.Infinite, cancellationToken);
                return null;
            }
        };

        OfficeImageExportTimeoutException exception = await Assert.ThrowsAsync<OfficeImageExportTimeoutException>(
            () => HtmlRenderTestDriver.RenderAsync(
                "<img src='https://assets.example.test/operation-timeout.png'>",
                options));

        Assert.Equal(timeout, exception.Timeout);
    }

    [Fact]
    public async Task HtmlRender_BoundsResolverMissesWithTheRequestBudget() {
        int calls = 0;
        var options = new HtmlRenderOptions {
            MaxConcurrentResourceLoads = 2,
            MaxResourceCount = 1,
            MaxResourceRequests = 2,
            ResourceResolver = (request, cancellationToken) => {
                Interlocked.Increment(ref calls);
                return Task.FromResult<HtmlResolvedResource?>(null);
            },
            ViewportWidth = 120D,
            Margins = HtmlRenderMargins.All(0D)
        };

        HtmlRenderDocument rendered = await HtmlRenderTestDriver.RenderAsync(
            "<img src='https://assets.example.test/1.png'><img src='https://assets.example.test/2.png'><img src='https://assets.example.test/3.png'>",
            options);

        Assert.Equal(2, calls);
        Assert.Contains(rendered.Diagnostics, diagnostic => diagnostic.Code == HtmlRenderDiagnosticCodes.ResourceRequestLimitExceeded);
    }

    [Fact]
    public void HtmlRender_DataImagesHonorTheConfiguredUrlPolicy() {
        string png = Convert.ToBase64String(PdfPngTestImages.CreateRgbPng(2, 2));
        string html = "<img id='blocked' src='data:image/png;base64," + png + "'>"
            + "<div id='blocked-background' style=\"width:10px;height:10px;background-image:url('data:image/png;base64," + png + "')\"></div>";

        HtmlRenderDocument rendered = HtmlRenderTestDriver.Render(HtmlConversionDocument.Parse(html), new HtmlRenderOptions {
            UrlPolicy = HtmlUrlPolicy.CreateWebOnlyProfile(),
            ViewportWidth = 40D,
            ViewportHeight = 40D,
            Margins = HtmlRenderMargins.All(0D)
        });
        IReadOnlyList<HtmlRenderVisual> visuals = EnumerateRenderVisuals(rendered.Pages[0].Visuals).ToList();

        Assert.Empty(visuals.OfType<HtmlRenderImage>());
        Assert.Empty(visuals.OfType<HtmlRenderImagePattern>());
        Assert.Empty(visuals.OfType<HtmlRenderDrawing>());
        Assert.Contains(rendered.Diagnostics, diagnostic => diagnostic.Code == "image-resource-rejected-by-policy");
    }

    [Fact]
    public async Task HtmlRender_IntersectsRenderPoliciesWithUntrustedDocumentPolicies() {
        const string source = "file:///approved/image.png";
        byte[] png = PdfPngTestImages.CreateRgbPng(2, 2);
        HtmlConversionDocument document = HtmlConversionDocument.Parse(
            "<a href='file:///secret/report.pdf'>Local report</a><img src='" + source + "' width='2' height='2'>");
        var resourcePolicy = HtmlUrlPolicy.CreateOfficeIMOProfile();
        resourcePolicy.DisallowFileUrls = false;
        int resolverCalls = 0;
        var options = new HtmlRenderOptions {
            UrlPolicy = resourcePolicy,
            ResourceUrlPolicy = resourcePolicy,
            ResourceResolver = (request, cancellationToken) => {
                resolverCalls++;
                return Task.FromResult<HtmlResolvedResource?>(new HtmlResolvedResource(png, "image/png"));
            },
            ViewportWidth = 40D,
            Margins = HtmlRenderMargins.All(0D)
        };

        HtmlRenderDocument rendered = await HtmlRenderTestDriver.RenderAsync(document, options);

        IReadOnlyList<HtmlRenderVisual> visuals = EnumerateRenderVisuals(rendered.Pages[0].Visuals).ToList();
        Assert.Equal(0, resolverCalls);
        Assert.Empty(visuals.OfType<HtmlRenderImage>());
        Assert.DoesNotContain(visuals.OfType<HtmlRenderText>(), text =>
            text.LinkUri?.StartsWith("file:", StringComparison.OrdinalIgnoreCase) == true);
        Assert.Contains(rendered.Diagnostics, diagnostic => diagnostic.Code == "image-resource-rejected-by-policy");
        Assert.Contains(rendered.Diagnostics, diagnostic => diagnostic.Code == "HyperlinkRejectedByPolicy");
    }

    [Fact]
    public async Task HtmlRender_TrustedDocumentAllowsExplicitFileResourcePolicy() {
        const string source = "file:///approved/image.png";
        byte[] png = PdfPngTestImages.CreateRgbPng(2, 2);
        HtmlConversionDocument document = HtmlConversionDocument.Parse(
            "<img src='" + source + "' width='2' height='2'>",
            HtmlLoadOptions.CreateTrustedProfile());
        var resourcePolicy = HtmlUrlPolicy.CreateOfficeIMOProfile();
        resourcePolicy.DisallowFileUrls = false;
        var options = new HtmlRenderOptions {
            ResourceUrlPolicy = resourcePolicy,
            ResourceResolver = (request, cancellationToken) => Task.FromResult<HtmlResolvedResource?>(
                new HtmlResolvedResource(png, "image/png")),
            ViewportWidth = 40D,
            Margins = HtmlRenderMargins.All(0D)
        };

        HtmlRenderDocument rendered = await HtmlRenderTestDriver.RenderAsync(document, options);

        Assert.Contains(EnumerateRenderVisuals(rendered.Pages[0].Visuals), visual => visual is HtmlRenderImage);
        Assert.DoesNotContain(rendered.Diagnostics, diagnostic => diagnostic.Code == "image-resource-rejected-by-policy");
    }

    [Fact]
    public void HtmlRender_ImageDataUrisHonorPerResourceBudgetsBeforeDecoding() {
        string png = Convert.ToBase64String(PdfPngTestImages.CreateRgbPng(8, 8));
        HtmlRenderDocument rendered = HtmlRenderTestDriver.Render(
            "<img id='oversized' src='data:image/png;base64," + png + "'>",
            new HtmlRenderOptions {
                MaxResourceBytes = 16L,
                MaxTotalResourceBytes = 1024L,
                ViewportWidth = 40D,
                Margins = HtmlRenderMargins.All(0D)
            });

        Assert.Empty(EnumerateRenderVisuals(rendered.Pages[0].Visuals).OfType<HtmlRenderImage>());
        Assert.Contains(rendered.Diagnostics, diagnostic => diagnostic.Code == HtmlRenderDiagnosticCodes.ResourceByteLimitExceeded);
    }

    [Theory]
    [InlineData("font/ttf")]
    [InlineData("binary/octet-stream")]
    public void HtmlRender_FontAndImageDataUrisShareOneOperationBudget(string contentType) {
        byte[] font = CreateHtmlRenderTestFont();
        string png = Convert.ToBase64String(PdfPngTestImages.CreateRgbPng(2, 2));
        string html = "<style>@font-face{font-family:BudgetFont;src:url('data:" + contentType + ";base64,"
            + Convert.ToBase64String(font)
            + "')}p{font-family:BudgetFont}</style><p>Font marker</p><img id='over-count' src='data:image/png;base64,"
            + png
            + "'>";

        HtmlRenderDocument rendered = HtmlRenderTestDriver.Render(HtmlConversionDocument.Parse(html), new HtmlRenderOptions {
            MaxResourceCount = 1,
            MaxResourceBytes = 1024L * 1024L,
            MaxTotalResourceBytes = 2L * 1024L * 1024L,
            ViewportWidth = 100D,
            Margins = HtmlRenderMargins.All(0D)
        });

        Assert.Single(rendered.Fonts.Faces);
        Assert.Empty(EnumerateRenderVisuals(rendered.Pages[0].Visuals).OfType<HtmlRenderImage>());
        Assert.Contains(rendered.Diagnostics, diagnostic => diagnostic.Code == HtmlRenderDiagnosticCodes.ResourceCountLimitExceeded);
    }

    [Fact]
    public void HtmlRender_EscapedFontFaceAtKeywordStillLoadsItsFace() {
        string html = "<style>@font\\-face{font-family:EscapedFace;src:url('data:font/ttf;base64,"
            + Convert.ToBase64String(CreateHtmlRenderTestFont())
            + "')}p{font-family:EscapedFace}</style><p>Escaped</p>";

        HtmlRenderDocument rendered = HtmlRenderTestDriver.Render(HtmlConversionDocument.Parse(html), new HtmlRenderOptions {
            ViewportWidth = 100D,
            Margins = HtmlRenderMargins.All(0D)
        });

        Assert.Single(rendered.Fonts.Faces);
    }

    [Fact]
    public void HtmlRender_InvalidInlineFontMimeDoesNotConsumeImageBudgetOrMislabelTheResource() {
        byte[] font = CreateHtmlRenderTestFont();
        string png = Convert.ToBase64String(PdfPngTestImages.CreateRgbPng(2, 2));
        string html = "<style>@font-face{font-family:Rejected;src:url('data:image/png;base64,"
            + Convert.ToBase64String(font)
            + "')}p{font-family:Rejected}</style><p>Fallback</p><img src='data:image/png;base64,"
            + png + "'>";

        HtmlRenderDocument rendered = HtmlRenderTestDriver.Render(HtmlConversionDocument.Parse(html), new HtmlRenderOptions {
            MaxResourceCount = 1,
            MaxResourceBytes = 1024L * 1024L,
            MaxTotalResourceBytes = 2L * 1024L * 1024L,
            ViewportWidth = 100D,
            Margins = HtmlRenderMargins.All(0D)
        });

        Assert.Empty(rendered.Fonts.Faces);
        Assert.Single(EnumerateRenderVisuals(rendered.Pages[0].Visuals).OfType<HtmlRenderImage>());
        Assert.Contains(rendered.Diagnostics,
            diagnostic => diagnostic.Code == HtmlRenderDiagnosticCodes.ResourceContentTypeRejected);
        Assert.DoesNotContain(rendered.Diagnostics,
            diagnostic => diagnostic.Code == HtmlRenderDiagnosticCodes.ResourceCountLimitExceeded);
    }

    [Fact]
    public void HtmlResourceSession_InlineAdmissionIsMimeAwareAtomicAndRecordsTheRequestedKind() {
        var session = new HtmlResourceSession(
            maxResourceBytes: 1024,
            maxTotalResourceBytes: 1024,
            maxResourceCount: 1,
            maxResourceRequests: 1);

        Assert.False(session.TryAcceptInline(HtmlResourceKind.Font, "data:image/png;base64,AA==",
            new HtmlResolvedResource(new byte[] { 0 }, "image/png"), out string rejectedCode, out _));
        Assert.Equal(HtmlRenderDiagnosticCodes.ResourceContentTypeRejected, rejectedCode);
        Assert.Equal(0, session.AcceptedResourceCount);
        Assert.Equal(0, session.AcceptedResourceBytes);

        Assert.True(session.TryAcceptInline(HtmlResourceKind.Font, "data:font/ttf;base64,AQ==",
            new HtmlResolvedResource(new byte[] { 1 }, "font/ttf"), out string acceptedCode, out _));
        Assert.Equal(string.Empty, acceptedCode);
        Assert.Equal(1, session.AcceptedResourceCount);
        Assert.Equal(1, session.AcceptedResourceBytes);
        Assert.Equal(HtmlResourceKind.Font, Assert.Single(session.Resources).Kind);
    }

    [Fact]
    public async Task HtmlRender_ResolverSvgMediaTypesWithParametersStayVectorForImagesAndBackgrounds() {
        byte[] svg = Encoding.UTF8.GetBytes("<svg xmlns='http://www.w3.org/2000/svg' viewBox='0 0 10 10'><rect width='10' height='10' fill='red'/></svg>");
        var options = new HtmlRenderOptions {
            BaseUri = new Uri("https://assets.example.test/"),
            ResourceResolver = (request, cancellationToken) => Task.FromResult<HtmlResolvedResource?>(
                new HtmlResolvedResource(svg, "image/svg+xml; charset=utf-8")),
            ViewportWidth = 80D,
            ViewportHeight = 40D,
            Margins = HtmlRenderMargins.All(0D)
        };

        HtmlRenderDocument rendered = await HtmlRenderTestDriver.RenderAsync(
            "<img id='vector' src='image.svg' style='width:10px;height:10px'>"
                + "<div id='vector-background' style=\"width:10px;height:10px;background:url('background.svg') no-repeat\"></div>",
            options);
        IReadOnlyList<HtmlRenderVisual> visuals = EnumerateRenderVisuals(rendered.Pages[0].Visuals).ToList();

        Assert.True(visuals.OfType<HtmlRenderDrawing>().Count() >= 2);
        Assert.Empty(visuals.OfType<HtmlRenderImage>());
    }
}
