using OfficeIMO.Html.Pdf;
using OfficeIMO.Mhtml;
using OfficeIMO.Tests;
using OfficeIMO.Tests.Pdf;
using PdfCore = OfficeIMO.Pdf;
using Xunit;

namespace OfficeIMO.Html.Tests;

public sealed class MhtmlDocumentTests {
    [Fact]
    public void CreatedArchiveDoesNotStateWhenItWasMade() {
        string archive = System.Text.Encoding.UTF8.GetString(MhtmlDocument.Create("<p>Page</p>", new MhtmlCreateOptions { Subject = "Page" }).ToBytes());

        Assert.Contains("Subject: Page", archive, StringComparison.Ordinal);
        Assert.DoesNotContain("\nDate:", archive, StringComparison.Ordinal);
    }

    [Theory]
    [InlineData(HtmlRenderIntentProfile.ScreenMediaPaged)]
    [InlineData(HtmlRenderIntentProfile.ScreenSnapshotPaged)]
    public async Task ExplicitScreenPdfIntentLoadsArchivedStylesheet(HtmlRenderIntentProfile profile) {
        var archive = MhtmlDocument.Create("<link rel='stylesheet' href='https://example.test/site.css'><p>HiddenByArchiveStyle</p><div>VisibleBody</div>", new MhtmlCreateOptions { Resources = new[] { new MhtmlResource(System.Text.Encoding.UTF8.GetBytes("p { display: none; }"),
                "text/css", contentLocation: "https://example.test/site.css") }, ContentLocation = "https://example.test/page.html" });
        HtmlRenderRequest request = HtmlRenderRequest.Create(profile, HtmlRenderEncoder.Pdf,
            new HtmlPdfExportOptions { ViewportWidth = 816, ViewportHeight = 900 });

        PdfCore.PdfDocumentConversionResult result = (await archive.RenderPdfAsync(request)).Output;
        string text = PdfCore.PdfReadDocument.Open(result.ToBytes()).ExtractText();

        Assert.Contains("VisibleBody", text, StringComparison.Ordinal);
        Assert.DoesNotContain("HiddenByArchiveStyle", text, StringComparison.Ordinal);
        Assert.DoesNotContain(result.Warnings, warning => warning.Code == HtmlRenderDiagnosticCodes.ResourceUnavailable);
    }

    [Fact]
    public async Task ScreenSnapshotClampsNegativeHeadingOutlineDestination() {
        var archive = MhtmlDocument.Create("<!DOCTYPE html><h1 style='position:relative;top:-100px'>ShiftedHeading</h1><p>Body</p>");
        HtmlRenderRequest request = HtmlRenderRequest.Create(
            HtmlRenderIntentProfile.ScreenSnapshotPaged,
            HtmlRenderEncoder.Pdf,
            new HtmlPdfExportOptions { ViewportWidth = 816, ViewportHeight = 900 });
        HtmlRenderDocument rendered = HtmlRenderEngine.Render(archive.HtmlDocument, request).Document;

        double headingY = Assert.Single(rendered.Headings).Y;
        Assert.True(headingY < 0D, $"Heading Y was {headingY}.");

        PdfCore.PdfDocumentConversionResult result = (await archive.RenderPdfAsync(request)).Output;

        Assert.Contains(PdfCore.PdfInspector.Inspect(result.ToBytes()).Bookmarks,
            outline => outline.Title == "ShiftedHeading");
    }

    [Fact]
    public async Task ChromiumSerializedShadowRootsRenderAssignedSlotsAndNestedSnapshots() {
        const string html = """
            <p>Before</p>
            <sample-card><template shadowmode="open"><div>ShadowStart <slot name="title">Unused title</slot>
            <slot>Unused default</slot> <slot name="missing">Fallback</slot>
            <sample-code><template shadowmode="closed"><pre>NestedCode</pre></template></sample-code>
            ShadowEnd</div></template><strong slot="title">AssignedTitle</strong> AssignedBody</sample-card>
            <template><p>OrdinaryTemplateMustStayInert</p></template>
            <p>After</p>
            """;
        var archive = MhtmlDocument.Create(html);

        var first = await archive.ToPdfAsync();
        string text = PdfCore.PdfReadDocument.Open(first.Value.ToBytes()).ExtractText();
        var second = await archive.ToPdfAsync();

        Assert.Contains("AssignedTitle", text, StringComparison.Ordinal);
        Assert.Contains("AssignedBody", text, StringComparison.Ordinal);
        Assert.Contains("Fallback", text, StringComparison.Ordinal);
        Assert.Contains("NestedCode", text, StringComparison.Ordinal);
        Assert.DoesNotContain("Unused title", text, StringComparison.Ordinal);
        Assert.DoesNotContain("Unused default", text, StringComparison.Ordinal);
        Assert.DoesNotContain("OrdinaryTemplateMustStayInert", text, StringComparison.Ordinal);
        Assert.Contains(first.Report.Diagnostics, warning => warning.Code == HtmlRenderDiagnosticCodes.SerializedShadowRootApproximated);
        Assert.Equal(text, PdfCore.PdfReadDocument.Open(second.Value.ToBytes()).ExtractText());
        Assert.Contains("<template shadowmode", archive.HtmlDocument.SourceHtml, StringComparison.Ordinal);
    }

    [Fact]
    public void SerializedShadowRootProjectionRequiresExplicitRenderOptionForOrdinaryHtml() {
        const string html = "<sample-card><template shadowmode='open'><p>HiddenSnapshot</p></template>VisibleLight</sample-card>";
        HtmlConversionDocument document = HtmlConversionDocument.Parse(html);

        string ordinary = PdfCore.PdfReadDocument.Open(document.ToPdf().ToBytes()).ExtractText();
        string projected = PdfCore.PdfReadDocument.Open((document.ToPdf(new HtmlPdfExportOptions {
            SerializedShadowRoots = HtmlSerializedShadowRoots.Enabled
        })).ToBytes()).ExtractText();

        Assert.Contains("VisibleLight", ordinary, StringComparison.Ordinal);
        Assert.DoesNotContain("HiddenSnapshot", ordinary, StringComparison.Ordinal);
        Assert.Contains("HiddenSnapshot", projected, StringComparison.Ordinal);
        Assert.DoesNotContain("VisibleLight", projected, StringComparison.Ordinal);
    }

    [Fact]
    public async Task MhtmlCallerCanDisableSerializedShadowRootProjection() {
        var archive = MhtmlDocument.Create("<sample-card><template shadowmode='open'><p>HiddenSnapshot</p></template>VisibleLight</sample-card>");

        var result = await archive.ToPdfAsync(new HtmlPdfExportOptions {
            SerializedShadowRoots = HtmlSerializedShadowRoots.Disabled
        });
        string text = PdfCore.PdfReadDocument.Open(result.Value.ToBytes()).ExtractText();

        Assert.Contains("VisibleLight", text, StringComparison.Ordinal);
        Assert.DoesNotContain("HiddenSnapshot", text, StringComparison.Ordinal);
        Assert.DoesNotContain(result.Report.Diagnostics,
            warning => warning.Code == HtmlRenderDiagnosticCodes.SerializedShadowRootApproximated);
    }

    [Fact]
    public async Task NestedSerializedShadowSlotsRetainOuterAssignmentThroughInnerDefaultSlot() {
        var archive = MhtmlDocument.Create("""
            <outer-el><template shadowmode="open">
              <inner-el><template shadowmode="open"><slot>InnerFallback</slot></template>
                <slot name="x">OuterFallback</slot></inner-el>
            </template><b slot="x">ChainedValue</b></outer-el>
            """);

        var result = await archive.ToPdfAsync();
        string text = PdfCore.PdfDocument.Load(new System.IO.MemoryStream(result.Value.ToBytes())).ExtractText();

        Assert.Contains("ChainedValue", text, StringComparison.Ordinal);
        Assert.DoesNotContain("InnerFallback", text, StringComparison.Ordinal);
        Assert.DoesNotContain("OuterFallback", text, StringComparison.Ordinal);
    }

    [Fact]
    public async Task ShadowScopedStylesDoNotLeakIntoUnrelatedMhtmlContent() {
        var archive = MhtmlDocument.Create("""
            <shadow-card><template shadowmode="open"><style>p { display:none }</style><p>InsideVisible</p></template></shadow-card>
            <p>OutsideVisible</p>
            """);

        var result = await archive.ToPdfAsync();
        string text = PdfCore.PdfDocument.Load(new System.IO.MemoryStream(result.Value.ToBytes())).ExtractText();

        Assert.Contains("InsideVisible", text, StringComparison.Ordinal);
        Assert.Contains("OutsideVisible", text, StringComparison.Ordinal);
        Assert.Contains(result.Report.Diagnostics, warning => warning.Code == HtmlRenderDiagnosticCodes.SerializedShadowStyleOmitted);
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public async Task RedirectTargetsPassTheFullUrlPolicyBeforeFetcherInvocation(bool rewriteTarget) {
        var document = MhtmlDocument.Create("<img src='https://example.test/start.png'>", new MhtmlCreateOptions { ContentLocation = "https://example.test/page.html" });
        var requested = new List<Uri>();
        var options = new HtmlRenderOptions {
            ResourceUrlPolicy = HtmlUrlPolicy.CreateWebOnlyProfile()
        };
        options.ResourceUrlPolicy.ResolvedUrlTransform = value =>
            value.Contains("/blocked.png", StringComparison.Ordinal)
                ? rewriteTarget
                    ? value.Replace("/blocked.png", "/rewritten.png")
                    : null
                : value;
        MhtmlRemoteResourcePolicy policy = MhtmlRemoteResourcePolicy.CreateSameOriginProfile(maxRedirects: 1);
        policy.ResourceFetcher = (request, cancellationToken) => {
            requested.Add(request.Uri);
            return Task.FromResult<MhtmlRemoteResourceResponse?>(
                MhtmlRemoteResourceResponse.Redirect(new Uri("/blocked.png", UriKind.Relative)));
        };
        document.ConfigureRenderOptions(options, policy);

        HtmlResolvedResource? resource = await options.ResourceResolver!(
            new HtmlRenderResourceRequest(
                new Uri("https://example.test/start.png"),
                "https://example.test/start.png",
                HtmlResourceKind.Image),
            CancellationToken.None);

        Assert.Null(resource);
        Assert.Equal(new[] { new Uri("https://example.test/start.png") }, requested);
    }

    [Fact]
    public void EmbeddedOnlyConfigurationPreservesCallerSharedResourceLimits() {
        var document = MhtmlDocument.Create("<p>Embedded only</p>");
        var options = new HtmlRenderOptions {
            MaxResourceBytes = 25L * 1024L * 1024L,
            MaxTotalResourceBytes = 100L * 1024L * 1024L,
            MaxResourceCount = 500,
            MaxResourceRequests = 1000,
            ResourceTimeout = TimeSpan.FromMinutes(2D)
        };

        document.ConfigureRenderOptions(options);

        Assert.Equal(25L * 1024L * 1024L, options.MaxResourceBytes);
        Assert.Equal(100L * 1024L * 1024L, options.MaxTotalResourceBytes);
        Assert.Equal(500, options.MaxResourceCount);
        Assert.Equal(1000, options.MaxResourceRequests);
        Assert.Equal(TimeSpan.FromMinutes(2D), options.ResourceTimeout);
    }

    [Fact]
    public async Task RedirectedStylesheetUsesFinalUriForDependenciesAndCanonicalIdentity() {
        var document = MhtmlDocument.Create("<link rel='stylesheet' href='https://example.test/style.css'><p>Redirected style</p>", new MhtmlCreateOptions { ContentLocation = "https://example.test/page.html" });
        var requested = new List<Uri>();
        byte[] png = PdfPngTestImages.CreateRgbPng(2, 2);
        MhtmlRemoteResourcePolicy policy = MhtmlRemoteResourcePolicy.CreateSameOriginProfile(maxRedirects: 1);
        policy.ResourceFetcher = (request, cancellationToken) => {
            requested.Add(request.Uri);
            MhtmlRemoteResourceResponse response = request.Uri.AbsolutePath switch {
                "/style.css" => MhtmlRemoteResourceResponse.Redirect(
                    new Uri("/assets/style.css", UriKind.Relative)),
                "/assets/style.css" => new MhtmlRemoteResourceResponse(
                    Encoding.UTF8.GetBytes("p{background-image:url(image.png)}"), "text/css"),
                "/assets/image.png" => new MhtmlRemoteResourceResponse(png, "image/png"),
                _ => new MhtmlRemoteResourceResponse(Array.Empty<byte>(), "application/octet-stream")
            };
            return Task.FromResult<MhtmlRemoteResourceResponse?>(response);
        };
        var options = new HtmlRenderOptions();
        document.ConfigureRenderOptions(options, policy);

        HtmlResourceSession session = await HtmlResourceSession.ResolveAsync(
            document.HtmlDocument.ResourceManifest, options);

        Assert.Contains(new Uri("https://example.test/assets/image.png"), requested);
        Assert.DoesNotContain(new Uri("https://example.test/image.png"), requested);
        Assert.Contains(session.Resources, entry =>
            entry.Kind == HtmlResourceKind.Stylesheet
            && entry.CanonicalSource == "https://example.test/assets/style.css");
    }

    [Fact]
    public void RemotePolicyRejectsRelationallyInconsistentResourceLimits() {
        var document = MhtmlDocument.Create("<p>Limits</p>", new MhtmlCreateOptions { ContentLocation = "https://example.test/page.html" });
        MhtmlRemoteResourcePolicy bytePolicy = MhtmlRemoteResourcePolicy.CreateSameOriginProfile();
        bytePolicy.MaxResourceBytes = 10;
        bytePolicy.MaxTotalResourceBytes = 5;

        ArgumentOutOfRangeException byteException = Assert.Throws<ArgumentOutOfRangeException>(
            () => document.ConfigureRenderOptions(new HtmlRenderOptions(), bytePolicy));
        Assert.Equal(nameof(MhtmlRemoteResourcePolicy.MaxTotalResourceBytes), byteException.ParamName);

        MhtmlRemoteResourcePolicy requestPolicy = MhtmlRemoteResourcePolicy.CreateSameOriginProfile();
        requestPolicy.MaxResourceCount = 2;
        requestPolicy.MaxResourceRequests = 1;

        ArgumentOutOfRangeException requestException = Assert.Throws<ArgumentOutOfRangeException>(
            () => document.ConfigureRenderOptions(new HtmlRenderOptions(), requestPolicy));
        Assert.Equal(nameof(MhtmlRemoteResourcePolicy.MaxResourceRequests), requestException.ParamName);
    }

    [Fact]
    public async Task ConcurrentRedirectBudgetFailuresEmitOneDiagnosticPerResource() {
        var document = MhtmlDocument.Create("<img src='https://example.test/a.png'><img src='https://example.test/b.png'>", new MhtmlCreateOptions { ContentLocation = "https://example.test/page.html" });
        int calls = 0;
        var bothFetchesStarted = new TaskCompletionSource<bool>(TaskCreationOptions.RunContinuationsAsynchronously);
        var options = new HtmlRenderOptions();
        MhtmlRemoteResourcePolicy policy = MhtmlRemoteResourcePolicy.CreateSameOriginProfile(maxRedirects: 1);
        policy.MaxResourceCount = 2;
        policy.MaxResourceRequests = 2;
        policy.ResourceFetcher = async (request, cancellationToken) => {
            if (Interlocked.Increment(ref calls) == 2) bothFetchesStarted.TrySetResult(true);
            await bothFetchesStarted.Task.ConfigureAwait(false);
            return MhtmlRemoteResourceResponse.Redirect(new Uri(request.Uri.AbsolutePath + ".next", UriKind.Relative));
        };
        document.ConfigureRenderOptions(options, policy);

        HtmlRenderDocument rendered = await HtmlRenderTestDriver.RenderAsync(document.HtmlDocument, options);

        Assert.Equal(2, calls);
        Assert.Equal(2, rendered.Diagnostics.Count(diagnostic =>
            diagnostic.Code == HtmlRenderDiagnosticCodes.ResourceRequestLimitExceeded));
    }

    [Fact]
    public async Task RedirectHopsConsumeTheOperationWideResourceRequestBudget() {
        var document = MhtmlDocument.Create("<img src='https://example.test/start.png'>", new MhtmlCreateOptions { ContentLocation = "https://example.test/page.html" });
        int calls = 0;
        var options = new HtmlRenderOptions();
        MhtmlRemoteResourcePolicy policy = MhtmlRemoteResourcePolicy.CreateSameOriginProfile(maxRedirects: 2);
        policy.MaxResourceCount = 1;
        policy.MaxResourceRequests = 1;
        policy.ResourceFetcher = (request, cancellationToken) => {
            calls++;
            return Task.FromResult<MhtmlRemoteResourceResponse?>(
                MhtmlRemoteResourceResponse.Redirect(new Uri("/next.png", UriKind.Relative)));
        };
        document.ConfigureRenderOptions(options, policy);

        HtmlRenderDocument rendered = await HtmlRenderTestDriver.RenderAsync(document.HtmlDocument, options);

        Assert.Equal(1, calls);
        Assert.Contains(rendered.Diagnostics, diagnostic =>
            diagnostic.Code == HtmlRenderDiagnosticCodes.ResourceRequestLimitExceeded);
    }

    [Fact]
    public void ConfigureRenderOptionsRetainsTheOriginalBinarySignature() {
        Assert.NotNull(typeof(MhtmlDocument).GetMethod(
            nameof(MhtmlDocument.ConfigureRenderOptions),
            new[] { typeof(HtmlRenderOptions) }));
    }

    [Fact]
    public async Task LoadSelectsDeclaredRootAndResolvesCidResource() {
        const string archive = "MIME-Version: 1.0\r\n" +
            "Subject: Saved page\r\n" +
            "Content-Type: multipart/related; boundary=archive; type=\"text/html\"; start=\"<root>\"\r\n\r\n" +
            "--archive\r\nContent-Type: image/png\r\nContent-ID: <logo>\r\n" +
            "Content-Transfer-Encoding: base64\r\n\r\nAQID\r\n" +
            "--archive\r\nContent-Type: text/html; charset=utf-8\r\nContent-ID: <root>\r\n" +
            "Content-Location: https://example.test/page/index.html\r\n\r\n" +
            "<html><body><img src=\"cid:logo\"></body></html>\r\n" +
            "--archive--\r\n";
        using var stream = new MemoryStream(Encoding.ASCII.GetBytes(archive));

        MhtmlDocument document = MhtmlDocument.Load(stream);
        HtmlResolvedResource? resolved = await document.CreateResourceResolver()(
            new HtmlRenderResourceRequest(new Uri("cid:logo"), "cid:logo", HtmlResourceKind.Image),
            CancellationToken.None);

        Assert.Contains("cid:logo", document.Html, StringComparison.Ordinal);
        Assert.Equal("root", document.RootContentId);
        Assert.Equal("https://example.test/page/index.html", document.ContentLocation);
        Assert.Equal(new Uri("https://example.test/page/index.html"), document.BaseUri);
        MhtmlResource resource = Assert.Single(document.Resources);
        Assert.Equal("logo", resource.ContentId);
        Assert.NotNull(resolved);
        Assert.Equal(new byte[] { 1, 2, 3 }, resolved!.Bytes);
        Assert.Equal("image/png", resolved.ContentType);
    }

    [Fact]
    public void LoadDoesNotExposeFirstRelatedHtmlRootAsAResource() {
        const string archive =
            "MIME-Version: 1.0\r\n" +
            "Subject: root first\r\n" +
            "Content-Type: multipart/related; boundary=archive; type=\"text/html\"; start=\"<root>\"\r\n\r\n" +
            "--archive\r\nContent-Type: text/html; charset=utf-8\r\nContent-ID: <root>\r\n" +
            "Content-Location: https://example.test/page/index.html\r\n\r\n" +
            "<html><body><img src=\"cid:logo\"></body></html>\r\n" +
            "--archive\r\nContent-Type: image/png\r\nContent-ID: <logo>\r\n" +
            "Content-Transfer-Encoding: base64\r\n\r\nAQID\r\n" +
            "--archive--\r\n";
        using var stream = new MemoryStream(Encoding.ASCII.GetBytes(archive));

        MhtmlDocument document = MhtmlDocument.Load(stream);

        MhtmlResource resource = Assert.Single(document.Resources);
        Assert.Equal("logo", resource.ContentId);
        Assert.Equal(new byte[] { 1, 2, 3 }, resource.Bytes);
    }

    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public void LoadRetainsAndDiagnosesHtmlResourceMatchingRootIdentifier(bool useContentId) {
        string start = useContentId ? "; start=\"<root>\"" : string.Empty;
        string identifier = useContentId
            ? "Content-ID: <root>\r\n"
            : "Content-Location: https://example.test/page/index.html\r\n";
        string archive =
            "MIME-Version: 1.0\r\n" +
            "Content-Type: multipart/related; boundary=archive; type=\"text/html\"" + start + "\r\n\r\n" +
            "--archive\r\nContent-Type: text/html; charset=utf-8\r\n" + identifier + "\r\n" +
            "<html><body>root</body></html>\r\n" +
            "--archive\r\nContent-Type: text/html; charset=utf-8\r\n" + identifier + "\r\n" +
            "<html><body>duplicate resource</body></html>\r\n" +
            "--archive--\r\n";
        using var stream = new MemoryStream(Encoding.ASCII.GetBytes(archive));

        MhtmlDocument document = MhtmlDocument.Load(stream);

        MhtmlResource resource = Assert.Single(document.Resources);
        Assert.Contains("duplicate resource", Encoding.UTF8.GetString(resource.Bytes), StringComparison.Ordinal);
        Assert.Contains(document.MimeDiagnostics, diagnostic => diagnostic.Code ==
            (useContentId
                ? MhtmlDiagnosticCodes.DuplicateContentId
                : MhtmlDiagnosticCodes.DuplicateContentLocation));
    }

    [Fact]
    public void LoadDiagnosesRelativeResourceAliasMatchingRelativeRootLocation() {
        const string archive =
            "MIME-Version: 1.0\r\n" +
            "Content-Type: multipart/related; boundary=archive; type=\"text/html\"\r\n\r\n" +
            "--archive\r\nContent-Type: text/html; charset=utf-8\r\n" +
            "Content-Location: page/index.html\r\n\r\n" +
            "<html><body>root</body></html>\r\n" +
            "--archive\r\nContent-Type: text/html; charset=utf-8\r\n" +
            "Content-Location: ./index.html\r\n\r\n" +
            "<html><body>duplicate resource</body></html>\r\n" +
            "--archive--\r\n";
        using var stream = new MemoryStream(Encoding.ASCII.GetBytes(archive));

        MhtmlDocument document = MhtmlDocument.Load(stream);

        Assert.Equal(new Uri("mhtml://archive/page/index.html"), document.BaseUri);
        Assert.Single(document.Resources);
        Assert.Contains(document.MimeDiagnostics,
            diagnostic => diagnostic.Code == MhtmlDiagnosticCodes.DuplicateContentLocation);
    }

    [Fact]
    public void LoadDoesNotTreatFallbackBaseAsDuplicateOfInvalidRootLocation() {
        const string archive =
            "MIME-Version: 1.0\r\n" +
            "Content-Type: multipart/related; boundary=archive; type=\"text/html\"\r\n\r\n" +
            "--archive\r\nContent-Type: text/html; charset=utf-8\r\n" +
            "Content-Location: http://[\r\n\r\n" +
            "<html><body>root</body></html>\r\n" +
            "--archive\r\nContent-Type: text/html; charset=utf-8\r\n" +
            "Content-Location: .\r\n\r\n" +
            "<html><body>related resource</body></html>\r\n" +
            "--archive--\r\n";
        using var stream = new MemoryStream(Encoding.ASCII.GetBytes(archive));

        MhtmlDocument document = MhtmlDocument.Load(stream);

        Assert.Equal(new Uri("mhtml://archive/"), document.BaseUri);
        Assert.Single(document.Resources);
        Assert.DoesNotContain(document.MimeDiagnostics,
            diagnostic => diagnostic.Code == MhtmlDiagnosticCodes.DuplicateContentLocation);
    }

    [Fact]
    public void ResourceContentRemainsAnImmutableSnapshotAfterConstructionAndLoad() {
        byte[] input = { 1, 2, 3 };
        var resource = new MhtmlResource(input, "image/png", contentId: "logo");
        input[0] = 9;
        byte[] firstRead = resource.Bytes;
        firstRead[1] = 9;

        var source = MhtmlDocument.Create("<img src='cid:logo'>", new MhtmlCreateOptions { Resources = new[] { resource }, RootContentId = "root" });
        using var stream = new MemoryStream(source.ToBytes());
        MhtmlResource loaded = Assert.Single(MhtmlDocument.Load(stream).Resources);
        byte[] loadedRead = loaded.Bytes;
        loadedRead[2] = 9;

        Assert.Equal(new byte[] { 1, 2, 3 }, resource.Bytes);
        Assert.Equal(new byte[] { 1, 2, 3 }, loaded.Bytes);
    }

    [Fact]
    public async Task ConfigureRenderOptionsAllowsPackageResourcesWithoutRelaxingHyperlinksOrFallbacks() {
        int fallbackCalls = 0;
        var document = MhtmlDocument.Create("<a href='cid:logo'>link</a><img src='cid:logo'>", new MhtmlCreateOptions { Resources = new[] { new MhtmlResource(new byte[] { 1, 2, 3 }, "image/png", contentId: "logo") }, ContentLocation = "file:///snapshot/page.html" });
        var options = new HtmlRenderOptions {
            UrlPolicy = HtmlUrlPolicy.CreateWebOnlyProfile(),
            ResourceResolver = (request, cancellationToken) => {
                fallbackCalls++;
                return Task.FromResult<HtmlResolvedResource?>(new HtmlResolvedResource(new byte[] { 4, 5, 6 }, "image/png"));
            }
        };

        document.ConfigureRenderOptions(options);

        Assert.DoesNotContain("cid", options.UrlPolicy.AllowedUrlSchemes);
        Assert.DoesNotContain(Uri.UriSchemeFile, options.UrlPolicy.AllowedUrlSchemes);
        Assert.True(options.UrlPolicy.DisallowFileUrls);
        Assert.NotNull(options.ResourceUrlPolicy);
        Assert.Contains("cid", options.ResourceUrlPolicy!.AllowedUrlSchemes);
        Assert.Contains(Uri.UriSchemeFile, options.ResourceUrlPolicy.AllowedUrlSchemes);
        Assert.False(options.ResourceUrlPolicy.DisallowFileUrls);
        Assert.NotNull(options.ResourceResolver);
        HtmlResolvedResource? embedded = await options.ResourceResolver!(
            new HtmlRenderResourceRequest(new Uri("cid:logo"), "cid:logo", HtmlResourceKind.Image),
            CancellationToken.None);
        HtmlResolvedResource? missingFile = await options.ResourceResolver(
            new HtmlRenderResourceRequest(new Uri("file:///outside/secret.png"), "file:///outside/secret.png", HtmlResourceKind.Image),
            CancellationToken.None);
        Assert.NotNull(embedded);
        Assert.Null(missingFile);
        Assert.Equal(0, fallbackCalls);
    }

    [Fact]
    public void ConversionDocumentPreservesOnlyArchiveBackedCidAndFileResources() {
        var document = MhtmlDocument.Create("<a href='cid:logo'>package link</a><img src='cid:logo'><img src='images/chart.png'><img src='file:///outside/secret.png'>", new MhtmlCreateOptions { Resources = new[] {
                new MhtmlResource(new byte[] { 1 }, "image/png", contentId: "logo", fileName: "logo.png"),
                new MhtmlResource(new byte[] { 2 }, "image/png", contentLocation: "images/chart.png", fileName: "chart.png")
            }, ContentLocation = "file:///snapshot/page.html" });

        string html = document.HtmlDocument.HtmlForConversion;

        Assert.Contains("src=\"cid:logo\"", html, StringComparison.OrdinalIgnoreCase);
        Assert.Contains("file:///snapshot/images/chart.png", html, StringComparison.OrdinalIgnoreCase);
        Assert.DoesNotContain("file:///outside/secret.png", html, StringComparison.OrdinalIgnoreCase);
        Assert.DoesNotContain("href=\"cid:logo\"", html, StringComparison.OrdinalIgnoreCase);
    }

    [Fact]
    public void ConstructedArchiveRoundTripsUnreferencedRelatedResource() {
        var resource = new MhtmlResource(Encoding.UTF8.GetBytes("body { color: black; }"),
            "text/css", contentLocation: "styles/site.css", fileName: "site.css");
        var document = MhtmlDocument.Create("<html><body>saved</body></html>", new MhtmlCreateOptions { Resources = new[] { resource }, ContentLocation = "https://example.test/page/index.html", RootContentId = "root", Subject = "Saved page" });

        byte[] bytes = document.ToBytes();
        string serialized = Encoding.ASCII.GetString(bytes);
        using var stream = new MemoryStream(bytes);
        MhtmlDocument roundTrip = MhtmlDocument.Load(stream);

        Assert.Contains("multipart/related", serialized, StringComparison.OrdinalIgnoreCase);
        Assert.Contains("type=\"text/html\"", serialized, StringComparison.OrdinalIgnoreCase);
        Assert.Contains("start=\"<root>\"", serialized, StringComparison.OrdinalIgnoreCase);
        Assert.Equal("Saved page", roundTrip.Subject);
        Assert.Equal("root", roundTrip.RootContentId);
        Assert.Equal("styles/site.css", Assert.Single(roundTrip.Resources).ContentLocation);
    }

    [Fact]
    public void ConstructedArchiveWithoutResourcesStillUsesRelatedContainer() {
        var document = MhtmlDocument.Create("<html><body>standalone</body></html>", new MhtmlCreateOptions { RootContentId = "root" });

        byte[] bytes = document.ToBytes();
        using var stream = new MemoryStream(bytes);
        MhtmlDocument roundTrip = MhtmlDocument.Load(stream);

        Assert.Equal("root", roundTrip.RootContentId);
        Assert.Empty(roundTrip.Resources);
    }

    [Fact]
    public void LoadRejectsOrdinaryEmailMessage() {
        const string message = "Subject: ordinary\r\nContent-Type: text/html; charset=utf-8\r\n\r\n<p>mail</p>\r\n";
        using var stream = new MemoryStream(Encoding.ASCII.GetBytes(message));

        OfficeInvalidFileException exception = Assert.Throws<OfficeInvalidFileException>(() => MhtmlDocument.Load(stream));

        Assert.Contains("multipart/related", exception.Message, StringComparison.OrdinalIgnoreCase);
    }

    [Fact]
    public async Task DuplicateIdentifiersAndLocationsAreFirstWinsAndDiagnosed() {
        var document = MhtmlDocument.Create("<img src='cid:logo'><img src='images/logo.png'>", new MhtmlCreateOptions { Resources = new[] {
                new MhtmlResource(new byte[] { 1 }, "image/png", "logo", "images/logo.png"),
                new MhtmlResource(new byte[] { 2 }, "image/png", "LOGO", "./images/logo.png")
            }, ContentLocation = "https://example.test/archive/page.html" });

        HtmlRenderResourceResolver resolver = document.CreateResourceResolver();
        HtmlResolvedResource? byId = await resolver(
            new HtmlRenderResourceRequest(new Uri("cid:logo"), "cid:logo", HtmlResourceKind.Image),
            CancellationToken.None);
        HtmlResolvedResource? byLocation = await resolver(
            new HtmlRenderResourceRequest(new Uri("https://example.test/archive/images/logo.png"), "images/logo.png", HtmlResourceKind.Image),
            CancellationToken.None);

        Assert.Equal(new byte[] { 1 }, byId!.Bytes);
        Assert.Equal(new byte[] { 1 }, byLocation!.Bytes);
        Assert.Contains(document.MimeDiagnostics, diagnostic => diagnostic.Code == MhtmlDiagnosticCodes.DuplicateContentId);
        Assert.Contains(document.MimeDiagnostics, diagnostic => diagnostic.Code == MhtmlDiagnosticCodes.DuplicateContentLocation);
    }

    [Fact]
    public void MalformedClosingBoundaryIsRecoveredWithStableMimeDiagnostic() {
        const string archive = "MIME-Version: 1.0\r\n" +
            "Content-Type: multipart/related; boundary=archive; type=\"text/html\"\r\n\r\n" +
            "--archive\r\nContent-Type: text/html; charset=utf-8\r\n\r\n" +
            "<p>Recovered</p>\r\n";
        using var stream = new MemoryStream(Encoding.ASCII.GetBytes(archive));

        MhtmlDocument document = MhtmlDocument.Load(stream);

        Assert.Contains("Recovered", document.Html, StringComparison.Ordinal);
        Assert.Contains(document.MimeDiagnostics, diagnostic => diagnostic.Code == "EMAIL_MIME_BOUNDARY_NOT_CLOSED");
    }

    [Fact]
    public void LegacyCharsetAndNestedRelatedResourcesFlowThroughSharedMimeReader() {
        Encoding.RegisterProvider(CodePagesEncodingProvider.Instance);
        Encoding legacy = Encoding.GetEncoding(1250);
        const string header = "MIME-Version: 1.0\r\n" +
            "Content-Type: multipart/related; boundary=outer; type=\"text/html\"\r\n\r\n" +
            "--outer\r\nContent-Type: multipart/alternative; boundary=inner\r\n\r\n" +
            "--inner\r\nContent-Type: text/plain; charset=windows-1250\r\n\r\nFallback\r\n" +
            "--inner\r\nContent-Type: text/html; charset=windows-1250\r\n" +
            "Content-Location: https://example.test/page.html\r\n\r\n";
        const string tail = "\r\n--inner--\r\n" +
            "--outer\r\nContent-Type: image/png\r\nContent-ID: <nested-logo>\r\n" +
            "Content-Transfer-Encoding: base64\r\n\r\nAQID\r\n--outer--\r\n";
        byte[] prefix = Encoding.ASCII.GetBytes(header);
        byte[] html = legacy.GetBytes("<p>Zażółć gęślą</p><img src='cid:nested-logo'>");
        byte[] suffix = Encoding.ASCII.GetBytes(tail);
        using var stream = new MemoryStream(prefix.Concat(html).Concat(suffix).ToArray());

        MhtmlDocument document = MhtmlDocument.Load(stream);

        Assert.Contains("Zażółć gęślą", document.Html, StringComparison.Ordinal);
        Assert.Equal("nested-logo", Assert.Single(document.Resources).ContentId);
    }

    [Fact]
    public async Task RemoteFallbackIsOfflineByDefaultAndSameOriginRedirectBoundedWhenEnabled() {
        var document = MhtmlDocument.Create("<img src='https://example.test/missing.png'>", new MhtmlCreateOptions { ContentLocation = "https://example.test/page.html" });
        int offlineCalls = 0;
        var offline = new HtmlRenderOptions {
            ResourceResolver = (request, cancellationToken) => {
                offlineCalls++;
                return Task.FromResult<HtmlResolvedResource?>(new HtmlResolvedResource(new byte[] { 1 }, "image/png"));
            }
        };
        document.ConfigureRenderOptions(offline);

        HtmlResolvedResource? offlineResult = await offline.ResourceResolver!(
            new HtmlRenderResourceRequest(new Uri("https://example.test/missing.png"), "https://example.test/missing.png", HtmlResourceKind.Image),
            CancellationToken.None);

        Assert.Null(offlineResult);
        Assert.Equal(0, offlineCalls);

        int boundedCalls = 0;
        var bounded = new HtmlRenderOptions();
        MhtmlRemoteResourcePolicy boundedPolicy = MhtmlRemoteResourcePolicy.CreateSameOriginProfile(maxRedirects: 1);
        boundedPolicy.ResourceFetcher = (request, cancellationToken) => {
            boundedCalls++;
            return Task.FromResult<MhtmlRemoteResourceResponse?>(request.RedirectNumber == 0
                ? MhtmlRemoteResourceResponse.Redirect(new Uri("/final.png", UriKind.Relative))
                : new MhtmlRemoteResourceResponse(new byte[] { 2 }, "image/png"));
        };
        document.ConfigureRenderOptions(bounded, boundedPolicy);

        HtmlResolvedResource? accepted = await bounded.ResourceResolver!(
            new HtmlRenderResourceRequest(new Uri("https://example.test/missing.png"), "https://example.test/missing.png", HtmlResourceKind.Image),
            CancellationToken.None);
        Assert.NotNull(accepted);
        Assert.Equal(2, boundedCalls);
        Assert.Equal(new Uri("https://example.test/final.png"), accepted!.FinalUri);
        Assert.Equal(1, accepted.RedirectCount);

        var missingFetcher = new HtmlRenderOptions();
        document.ConfigureRenderOptions(missingFetcher, MhtmlRemoteResourcePolicy.CreateSameOriginProfile(maxRedirects: 1));
        HtmlResolvedResource? missingFetcherResult = await missingFetcher.ResourceResolver!(
            new HtmlRenderResourceRequest(new Uri("https://example.test/missing.png"), "https://example.test/missing.png", HtmlResourceKind.Image),
            CancellationToken.None);
        Assert.Null(missingFetcherResult);

        int redirectedCalls = 0;
        var redirected = new HtmlRenderOptions();
        MhtmlRemoteResourcePolicy redirectedPolicy = MhtmlRemoteResourcePolicy.CreateSameOriginProfile(maxRedirects: 1);
        redirectedPolicy.ResourceFetcher = (request, cancellationToken) => {
            redirectedCalls++;
            return Task.FromResult<MhtmlRemoteResourceResponse?>(
                MhtmlRemoteResourceResponse.Redirect(new Uri("https://other.test/image.png")));
        };
        document.ConfigureRenderOptions(redirected, redirectedPolicy);
        HtmlResolvedResource? rejected = await redirected.ResourceResolver!(
            new HtmlRenderResourceRequest(new Uri("https://example.test/missing.png"), "https://example.test/missing.png", HtmlResourceKind.Image),
            CancellationToken.None);

        Assert.Null(rejected);
        Assert.Equal(1, redirectedCalls);
    }

    [Fact]
    public void ActiveContentRemainsFilteredByManagedHtmlTier() {
        var document = MhtmlDocument.Create("<script>alert(1)</script><p>safe</p>");

        Assert.DoesNotContain("alert(1)", document.HtmlDocument.HtmlForConversion, StringComparison.OrdinalIgnoreCase);
        Assert.Contains("<script></script>", document.HtmlDocument.HtmlForConversion, StringComparison.OrdinalIgnoreCase);
        Assert.Contains("safe", document.HtmlDocument.HtmlForConversion, StringComparison.Ordinal);
    }

    [Fact]
    public void MalformedLegacyNestedArchiveConvertsThroughManagedPdfTierWithMimeDiagnostics() {
        Encoding.RegisterProvider(CodePagesEncodingProvider.Instance);
        Encoding legacy = Encoding.GetEncoding(1250);
        const string header = "MIME-Version: 1.0\r\n" +
            "Content-Type: multipart/related; boundary=outer; type=\"text/html\"\r\n\r\n" +
            "--outer\r\nContent-Type: multipart/alternative; boundary=inner\r\n\r\n" +
            "--inner\r\nContent-Type: text/html; charset=windows-1250\r\n" +
            "Content-Location: https://example.test/page.html\r\n\r\n";
        string tail = "\r\n--inner--\r\n" +
            "--outer\r\nContent-Type: image/png\r\nContent-ID: <logo>\r\n" +
            "Content-Transfer-Encoding: base64\r\n\r\n" +
            Convert.ToBase64String(PdfPngTestImages.CreateRgbPng(2, 2)) + "\r\n";
        byte[] prefix = Encoding.ASCII.GetBytes(header);
        byte[] html = legacy.GetBytes("<script>document.write('executed')</script><h1>Zażółć MHTML</h1><img src='cid:logo'>");
        byte[] suffix = Encoding.ASCII.GetBytes(tail);
        using var stream = new MemoryStream(prefix.Concat(html).Concat(suffix).ToArray());

        MhtmlDocument document = MhtmlDocument.Load(stream);
        PdfCore.PdfDocument result = document.ToPdf(null, out OfficeConversionReport resultReport);
        string text = PdfCore.PdfDocument.Load(new System.IO.MemoryStream(result.ToBytes(new OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeLossPolicy.Report }))).ExtractText();

        Assert.Contains("Zażółć MHTML", text, StringComparison.Ordinal);
        Assert.DoesNotContain("executed", text, StringComparison.OrdinalIgnoreCase);
        Assert.Contains(resultReport.Diagnostics, warning => warning.Code == "EMAIL_MIME_BOUNDARY_NOT_CLOSED");
    }

    [Fact]
    public async Task ExplicitSameOriginRemotePolicyFlowsThroughMhtmlPdfAndRejectsRedirectEscape() {
        var document = MhtmlDocument.Create("<img src='https://example.test/allowed.png'><img src='https://example.test/escaped.png'>", new MhtmlCreateOptions { ContentLocation = "https://example.test/page.html" });
        int calls = 0;
        var options = new HtmlPdfExportOptions {
            PdfOptions = { ResourcePolicy = PdfCore.PdfResourcePolicy.CreateTrustedHost() }
        };
        MhtmlRemoteResourcePolicy remotePolicy = MhtmlRemoteResourcePolicy.CreateSameOriginProfile(maxRedirects: 1);
        remotePolicy.ResourceFetcher = (request, cancellationToken) => {
                calls++;
                return Task.FromResult<MhtmlRemoteResourceResponse?>(
                    request.Uri.AbsolutePath.EndsWith("escaped.png", StringComparison.Ordinal)
                        ? MhtmlRemoteResourceResponse.Redirect(new Uri("https://other.test/escaped.png"))
                        : new MhtmlRemoteResourceResponse(PdfPngTestImages.CreateRgbPng(2, 2), "image/png"));
        };
        document.ConfigureRenderOptions(options, remotePolicy);

        var result = await document.ToPdfAsync(options);

        Assert.Equal(2, calls);
        Assert.Single(PdfCore.PdfImageExtractor.ExtractImages(result.Value.ToBytes()), image => image.IsImageFile);
        Assert.Contains(result.Report.Diagnostics, warning => warning.Code == HtmlRenderDiagnosticCodes.ResourceUnavailable);
    }

    [Fact]
    public void ToBytesReportsTheArchiveAsMhtml() {
        const string archive =
            "MIME-Version: 1.0\r\n" +
            "Content-Type: multipart/related; boundary=archive; type=\"text/html\"\r\n\r\n" +
            "--archive\r\nContent-Type: text/html; charset=utf-8\r\n\r\n" +
            "<html><body>Hello</body></html>\r\n" +
            "--archive--\r\n";
        MhtmlDocument document = MhtmlDocument.Load(new MemoryStream(Encoding.ASCII.GetBytes(archive)));
        OfficeConversionReport? delivered = null;

        byte[] bytes = document.ToBytes(new MhtmlSaveOptions { OnReport = report => delivered = report });

        Assert.NotEmpty(bytes);
        Assert.NotNull(delivered);
        Assert.Equal("MHTML", delivered!.Target);
    }
}
