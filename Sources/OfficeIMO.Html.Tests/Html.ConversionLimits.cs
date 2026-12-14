using OfficeIMO.Html;
using System.Text;
using Xunit;

namespace OfficeIMO.Tests;

public sealed class HtmlConversionLimitTests {
    [Fact]
    public void HtmlConversionOptions_TrustSelectsOneConsistentDefaultProfile() {
        var untrusted = new HtmlConversionDocumentOptions();
        var trusted = new HtmlConversionDocumentOptions { Trust = HtmlInputTrust.Trusted };

        Assert.True(untrusted.UrlPolicy.DisallowFileUrls);
        Assert.False(untrusted.UrlPolicy.AllowDataUrls);
        Assert.NotNull(untrusted.Limits.MaxHtmlNodes);
        Assert.NotNull(untrusted.Limits.MaxCssTokens);
        Assert.NotNull(untrusted.Limits.MaxCssSyntaxNodes);
        Assert.Equal(64, untrusted.Limits.MaxResponsiveImageCandidates);
        Assert.Equal(64 * 1024, untrusted.Limits.MaxResponsiveImageSizesCharacters);

        Assert.False(trusted.UrlPolicy.DisallowFileUrls);
        Assert.True(trusted.UrlPolicy.AllowDataUrls);
        Assert.Null(trusted.Limits.MaxHtmlNodes);
        Assert.Null(trusted.Limits.MaxCssTokens);
        Assert.Null(trusted.Limits.MaxCssSyntaxNodes);
        Assert.Null(trusted.Limits.MaxResponsiveImageCandidates);
        Assert.Null(trusted.Limits.MaxResponsiveImageSizesCharacters);
    }

    [Fact]
    public void HtmlConversionOptions_ExplicitPolicyAndLimitsSurviveTrustChanges() {
        var explicitPolicy = HtmlUrlPolicy.CreateHyperlinkProfile();
        var explicitLimits = new HtmlConversionLimits { MaxHtmlNodes = 17 };
        var options = new HtmlConversionDocumentOptions {
            UrlPolicy = explicitPolicy,
            Limits = explicitLimits,
            Trust = HtmlInputTrust.Trusted
        };

        Assert.Same(explicitPolicy, options.UrlPolicy);
        Assert.Same(explicitLimits, options.Limits);
        Assert.Equal(17, options.Limits.MaxHtmlNodes);
        Assert.True(options.UrlPolicy.DisallowFileUrls);
    }

    [Fact]
    public void HtmlConversionOptions_ResourcePolicyDoesNotDependOnInitializerOrder() {
        var trustFirst = new HtmlConversionDocumentOptions {
            Trust = HtmlInputTrust.Trusted,
            UrlPolicy = HtmlUrlPolicy.CreateWebOnlyProfile()
        };
        var policyFirst = new HtmlConversionDocumentOptions {
            UrlPolicy = HtmlUrlPolicy.CreateWebOnlyProfile(),
            Trust = HtmlInputTrust.Trusted
        };

        Assert.True(trustFirst.ResourceUrlPolicy.RestrictUrlSchemes);
        Assert.True(policyFirst.ResourceUrlPolicy.RestrictUrlSchemes);
        Assert.True(trustFirst.ResourceUrlPolicy.DisallowFileUrls);
        Assert.True(policyFirst.ResourceUrlPolicy.DisallowFileUrls);
        Assert.Equal(trustFirst.ResourceUrlPolicy.AllowedUrlSchemes.OrderBy(value => value),
            policyFirst.ResourceUrlPolicy.AllowedUrlSchemes.OrderBy(value => value));
    }

    [Fact]
    public void HtmlConversionOptions_RejectUnknownTrustAndProfileValues() {
        Assert.Throws<ArgumentOutOfRangeException>(() => HtmlConversionDocument.Parse(
            "<p>x</p>",
            new HtmlConversionDocumentOptions { Trust = (HtmlInputTrust)999 }));
        Assert.Throws<ArgumentOutOfRangeException>(() => HtmlConversionDocument.Parse(
            "<p>x</p>",
            new HtmlConversionDocumentOptions { Profile = (HtmlConversionProfile)999 }));
    }

    [Fact]
    public async Task HtmlConversionDocument_SourceLimitBoundsTheUndeclaredEncodingCheck() {
        // 1 MiB of undeclared ASCII: the UTF-8 check must stop near the character limit instead of reading it all.
        byte[] html = Encoding.ASCII.GetBytes("<p>" + new string('a', 1024 * 1024) + "</p>");
        var sync = new ReadCountingStream(html);
        var async = new ReadCountingStream(html);

        Assert.Throws<OfficeLimitExceededException>(() =>
            HtmlConversionDocument.Load(sync, Options(limits => limits.MaxInputCharacters = 100)));
        await Assert.ThrowsAsync<OfficeLimitExceededException>(() =>
            HtmlConversionDocument.LoadAsync(async, Options(limits => limits.MaxInputCharacters = 100)));

        Assert.All(new[] { sync, async }, stream => Assert.True(stream.BytesRead < 64 * 1024, stream.BytesRead + " bytes read"));
    }

    private sealed class ReadCountingStream : MemoryStream {
        public ReadCountingStream(byte[] buffer) : base(buffer, writable: false) { }
        public long BytesRead { get; private set; }
        public override int Read(byte[] buffer, int offset, int count) {
            int read = base.Read(buffer, offset, count);
            BytesRead += read;
            return read;
        }
#if NET8_0_OR_GREATER
        public override int Read(Span<byte> buffer) {
            int read = base.Read(buffer);
            BytesRead += read;
            return read;
        }
        public override Task<int> ReadAsync(byte[] buffer, int offset, int count, CancellationToken cancellationToken) =>
            Task.FromResult(Read(buffer, offset, count));
        public override ValueTask<int> ReadAsync(Memory<byte> buffer, CancellationToken cancellationToken = default) =>
            new(Read(buffer.Span));
#endif
    }

    [Fact]
    public void HtmlConversionDocument_RejectsSourceAndDomBeforeAnalysis() {
        OfficeLimitExceededException sourceException = Assert.Throws<OfficeLimitExceededException>(() =>
            HtmlConversionDocument.Parse("<p>too long</p>", Options(limits => limits.MaxInputCharacters = 8)));
        OfficeLimitExceededException nodeException = Assert.Throws<OfficeLimitExceededException>(() =>
            HtmlConversionDocument.Parse("<main><p>one</p><p>two</p></main>", Options(limits => limits.MaxHtmlNodes = 4)));
        OfficeLimitExceededException depthException = Assert.Throws<OfficeLimitExceededException>(() =>
            HtmlConversionDocument.Parse("<main><section><p>deep</p></section></main>", Options(limits => limits.MaxHtmlDepth = 3)));

        Assert.Equal(HtmlRenderDiagnosticCodes.InputCharacterLimitExceeded, sourceException.Code);
        Assert.Equal(HtmlRenderDiagnosticCodes.NodeLimitExceeded, nodeException.Code);
        Assert.Equal(HtmlConversionDiagnosticCodes.HtmlDepthLimitExceeded, depthException.Code);
    }

    [Fact]
    public void HtmlConversionDocument_EnforcesEmbeddedCssBytesBeforeAnalysis() {
        var limits = HtmlConversionLimits.UntrustedDefaults;
        limits.MaxCssBytes = 8;
        limits.MaxTotalCssBytes = 16;

        OfficeLimitExceededException exception = Assert.Throws<OfficeLimitExceededException>(() =>
            HtmlConversionDocument.Parse("<style>.a{color:red}</style><p class='a'>x</p>", new HtmlConversionDocumentOptions { Limits = limits }));

        Assert.Equal(HtmlConversionDiagnosticCodes.CssSizeLimitExceeded, exception.Code);
        Assert.Equal(nameof(HtmlConversionLimits.MaxCssBytes), exception.LimitName);
    }

    [Fact]
    public void HtmlConversionDocument_AllowsTotalCssBudgetBelowPerStylesheetBudget() {
        var limits = HtmlConversionLimits.UntrustedDefaults;
        limits.MaxCssBytes = 64;
        limits.MaxTotalCssBytes = 8;

        OfficeLimitExceededException exception = Assert.Throws<OfficeLimitExceededException>(() =>
            HtmlConversionDocument.Parse("<style>.a{color:red}</style>", new HtmlConversionDocumentOptions { Limits = limits }));

        Assert.Equal(HtmlConversionDiagnosticCodes.CssTotalSizeLimitExceeded, exception.Code);
        Assert.Equal(nameof(HtmlConversionLimits.MaxTotalCssBytes), exception.LimitName);
        Assert.Equal(8L, exception.Limit);
    }

    [Fact]
    public void HtmlConversionDocument_EnforcesSharedDomAndCssLimitsInsideSrcDoc() {
        const string html = "<iframe srcdoc=\"<style>.a{color:red}</style><main><p>x</p></main>\"></iframe>";
        OfficeLimitExceededException nodeException = Assert.Throws<OfficeLimitExceededException>(() =>
            HtmlConversionDocument.Parse(html, Options(limits => limits.MaxHtmlNodes = 6)));

        var cssLimits = HtmlConversionLimits.UntrustedDefaults;
        cssLimits.MaxCssBytes = 8;
        cssLimits.MaxTotalCssBytes = 16;
        OfficeLimitExceededException cssException = Assert.Throws<OfficeLimitExceededException>(() =>
            HtmlConversionDocument.Parse(html, new HtmlConversionDocumentOptions { Limits = cssLimits }));

        Assert.Equal(HtmlRenderDiagnosticCodes.NodeLimitExceeded, nodeException.Code);
        Assert.Equal(HtmlConversionDiagnosticCodes.CssSizeLimitExceeded, cssException.Code);
    }

    [Fact]
    public void RawNormalizerAndResourceOverloadsHonorCallerSourceLimitsBeforeParsing() {
        var limits = HtmlConversionLimits.UntrustedDefaults;
        limits.MaxInputCharacters = 8;

        OfficeLimitExceededException normalizeException = Assert.Throws<OfficeLimitExceededException>(() =>
            HtmlNormalizer.Normalize("<p>too long</p>", new HtmlNormalizationOptions { Limits = limits }));
        OfficeLimitExceededException resourceException = Assert.Throws<OfficeLimitExceededException>(() =>
            HtmlResourcePipeline.BuildManifest("<p>too long</p>", new HtmlResourcePipelineOptions { Limits = limits }));

        Assert.Equal(HtmlRenderDiagnosticCodes.InputCharacterLimitExceeded, normalizeException.Code);
        Assert.Equal(HtmlRenderDiagnosticCodes.InputCharacterLimitExceeded, resourceException.Code);
    }

    [Fact]
    public void HtmlConversionDocument_EnforcesSemanticAttributeSizeBeforeAdapters() {
        var limits = HtmlConversionLimits.UntrustedDefaults;
        limits.MaxSemanticMetadataCharacters = 4;

        OfficeLimitExceededException exception = Assert.Throws<OfficeLimitExceededException>(() =>
            HtmlConversionDocument.Parse(
                "<main data-officeimo-profile='oversized'></main>",
                new HtmlConversionDocumentOptions { Limits = limits }));

        Assert.Equal(HtmlConversionDiagnosticCodes.SemanticMetadataLimitExceeded, exception.Code);
        Assert.Equal(nameof(HtmlConversionLimits.MaxSemanticMetadataCharacters), exception.LimitName);
    }

    [Fact]
    public void HtmlConversionDocument_UsesOneResponsiveCandidateLimitForNormalizationAndResources() {
        var limits = HtmlConversionLimits.UntrustedDefaults;
        limits.MaxResponsiveImageCandidates = 1;
        HtmlConversionDocument document = HtmlConversionDocument.Parse(
            "<img srcset='https://example.test/first.png 1x, https://example.test/second.png 2x'>",
            new HtmlConversionDocumentOptions { Limits = limits });

        Assert.Contains("first.png", document.HtmlForConversion, StringComparison.Ordinal);
        Assert.DoesNotContain("second.png", document.HtmlForConversion, StringComparison.Ordinal);
        Assert.Single(document.ResourceManifest.Resources, resource => resource.Source.Contains("first.png", StringComparison.Ordinal));
        Assert.DoesNotContain(document.ResourceManifest.Resources, resource => resource.Source.Contains("second.png", StringComparison.Ordinal));
    }

    [Fact]
    public void HtmlConversionDocument_UsesSeparateHyperlinkAndResourcePoliciesInTheManifest() {
        HtmlConversionDocument document = HtmlConversionDocument.Parse(
            "<a href='data:text/plain,blocked'>link</a><img src='data:image/png;base64,AQID'>");

        HtmlResourceReference hyperlink = Assert.Single(document.ResourceManifest.Resources,
            resource => resource.Kind == HtmlResourceKind.Hyperlink);
        HtmlResourceReference image = Assert.Single(document.ResourceManifest.Resources,
            resource => resource.Kind == HtmlResourceKind.Image);

        Assert.False(hyperlink.IsAllowed);
        Assert.True(image.IsAllowed);
    }

    [Fact]
    public void HtmlConversionDocument_DefersStyleWorkAndEnforcesItsComplexityBudgetOnDemand() {
        var limits = HtmlConversionLimits.UntrustedDefaults;
        limits.MaxCssRules = 1;
        HtmlConversionDocument document = HtmlConversionDocument.Parse(
            "<style>.a{color:red}.b{color:blue}</style><p class='a b'>x</p>",
            new HtmlConversionDocumentOptions { Limits = limits, IncludeNormalizedHtml = false });

        Assert.Contains("class='a b'", document.SourceHtml);
        Assert.NotNull(document.LogicalDocument);
        OfficeLimitExceededException exception = Assert.Throws<OfficeLimitExceededException>(() => _ = document.StyleSummary);
        Assert.Equal(HtmlConversionDiagnosticCodes.CssRuleLimitExceeded, exception.Code);
    }

    [Fact]
    public void HtmlConversionDocument_RetainsOnlySelectorsWithPossibleDocumentOwners() {
        var limits = HtmlConversionLimits.UntrustedDefaults;
        limits.MaxCssRules = 1;
        limits.MaxCssRuleCandidates = 3;
        HtmlConversionDocument document = HtmlConversionDocument.Parse(
            "<style>.absent{color:red}p{color:blue}</style><p>Text</p>",
            new HtmlConversionDocumentOptions { Limits = limits });

        _ = document.StyleSummary;
        Assert.Equal("rgba(0, 0, 255, 1)", HtmlComputedStyleEngine.Compute(document)[document.Document.QuerySelector("p")!].GetValue("color"));
    }

    [Fact]
    public void HtmlConversionDocument_Counts_Unsupported_Css_Before_Cascade_Filtering() {
        var limits = HtmlConversionLimits.UntrustedDefaults;
        limits.MaxCssRules = 1;
        HtmlConversionDocument document = HtmlConversionDocument.Parse(
            "<style>.a{x-officeimo-unknown-a:1}.b{x-officeimo-unknown-b:2}</style><p class='a b'>x</p>",
            new HtmlConversionDocumentOptions { Limits = limits, IncludeNormalizedHtml = false });

        OfficeLimitExceededException exception = Assert.Throws<OfficeLimitExceededException>(() => _ = document.StyleSummary);

        Assert.Equal(HtmlConversionDiagnosticCodes.CssRuleLimitExceeded, exception.Code);
    }

    [Fact]
    public void HtmlConversionDocument_BoundsNestedSelectorExpansionBeforeCascadeWork() {
        var limits = HtmlConversionLimits.UntrustedDefaults;
        limits.MaxCssSelectorCharacters = 24;
        HtmlConversionDocument document = HtmlConversionDocument.Parse(
            "<style>.alpha,.beta{& .one,& .two{color:red}}</style><p class='alpha'><span class='one'>x</span></p>",
            new HtmlConversionDocumentOptions { Limits = limits, IncludeNormalizedHtml = false });

        OfficeLimitExceededException exception = Assert.Throws<OfficeLimitExceededException>(() => _ = document.StyleSummary);

        Assert.Equal(HtmlConversionDiagnosticCodes.CssSelectorExpansionLimitExceeded, exception.Code);
        Assert.Equal(nameof(HtmlConversionLimits.MaxCssSelectorCharacters), exception.LimitName);
    }

    [Fact]
    public void HtmlConversionDocument_CountsRetainedStringSetRuleOnce() {
        var limits = HtmlConversionLimits.UntrustedDefaults;
        limits.MaxCssRules = 1;
        HtmlConversionDocument document = HtmlConversionDocument.Parse(
            "<style>.target{string-set:chapter content()}</style><p class='target'>x</p>",
            new HtmlConversionDocumentOptions { Limits = limits, IncludeNormalizedHtml = false });

        _ = document.StyleSummary;
    }

    [Fact]
    public void HtmlConversionDocument_EnforcesCssNestingDepthBeforeRetainedDeclarationTraversal() {
        var limits = HtmlConversionLimits.UntrustedDefaults;
        limits.MaxCssNestingDepth = 4;
        string css = string.Concat(Enumerable.Repeat("@media all{", 1024))
            + ".target{string-set:chapter content()}"
            + new string('}', 1024);
        HtmlConversionDocument document = HtmlConversionDocument.Parse(
            "<style>" + css + "</style><p class='target'>x</p>",
            new HtmlConversionDocumentOptions { Limits = limits, IncludeNormalizedHtml = false });

        OfficeLimitExceededException exception = Assert.Throws<OfficeLimitExceededException>(() => _ = document.StyleSummary);

        Assert.Equal(HtmlConversionDiagnosticCodes.CssNestingDepthLimitExceeded, exception.Code);
        Assert.Equal(nameof(HtmlConversionLimits.MaxCssNestingDepth), exception.LimitName);
    }

    [Fact]
    public void HtmlResourcePipeline_EnforcesCssNestingDepthBeforeFontFaceParsing() {
        var limits = HtmlConversionLimits.UntrustedDefaults;
        limits.MaxCssNestingDepth = 4;
        string css = string.Concat(Enumerable.Repeat("@media all{", 1024))
            + "@font-face{font-family:Nested;src:url('nested.woff2')}"
            + new string('}', 1024);

        OfficeLimitExceededException exception = Assert.Throws<OfficeLimitExceededException>(() =>
            HtmlResourcePipeline.BuildManifest(
                "<style>" + css + "</style>",
                new HtmlResourcePipelineOptions { Limits = limits }));

        Assert.Equal(HtmlConversionDiagnosticCodes.CssNestingDepthLimitExceeded, exception.Code);
        Assert.Equal(nameof(HtmlConversionLimits.MaxCssNestingDepth), exception.LimitName);
    }

    [Fact]
    public void HtmlRender_EnforcesCssNestingDepthBeforeParsingAdditionalStylesheets() {
        var limits = HtmlConversionLimits.UntrustedDefaults;
        limits.MaxCssNestingDepth = 4;
        HtmlConversionDocument document = HtmlConversionDocument.Parse(
            "<p>Body</p>",
            new HtmlConversionDocumentOptions { Limits = limits, IncludeNormalizedHtml = false });
        var options = new HtmlRenderOptions();
        options.AdditionalStylesheets.Add(
            string.Concat(Enumerable.Repeat("@supports(display:block){", 1024))
            + ".target{color:red}"
            + new string('}', 1024));

        OfficeLimitExceededException exception = Assert.Throws<OfficeLimitExceededException>(() =>
            HtmlRenderTestDriver.Render(document, options));

        Assert.Equal(HtmlConversionDiagnosticCodes.CssNestingDepthLimitExceeded, exception.Code);
        Assert.Equal(nameof(HtmlConversionLimits.MaxCssNestingDepth), exception.LimitName);
    }

    [Fact]
    public async Task HtmlRenderAsync_UsesDocumentCssNestingLimitsForExternalStylesheetAnalysis() {
        var limits = HtmlConversionLimits.UntrustedDefaults;
        limits.MaxCssNestingDepth = 72;
        HtmlConversionDocument document = HtmlConversionDocument.Parse(
            "<link rel='stylesheet' href='https://assets.example.test/deep.css'><p class='target'>Body</p>",
            new HtmlConversionDocumentOptions { Limits = limits });
        string css = string.Concat(Enumerable.Repeat("@media all{", 70))
            + ".target{color:red}"
            + new string('}', 70);
        var options = new HtmlRenderOptions {
            UrlPolicy = HtmlUrlPolicy.CreateWebOnlyProfile(),
            ResourceResolver = (request, _) => Task.FromResult<HtmlResolvedResource?>(
                new HtmlResolvedResource(Encoding.UTF8.GetBytes(css), "text/css"))
        };

        HtmlRenderDocument rendered = await HtmlRenderTestDriver.RenderAsync(document, options);

        HtmlRenderText text = Assert.Single(
            rendered.Pages[0].Visuals.OfType<HtmlRenderText>(),
            visual => visual.Text.Contains("Body", StringComparison.Ordinal));
        Assert.Equal(OfficeIMO.OfficeColor.Red, text.Color);
    }

    [Fact]
    public void HtmlResourcePipeline_DoesNotCountEscapedBracesAsCssRuleBlocks() {
        var limits = HtmlConversionLimits.UntrustedDefaults;
        limits.MaxCssNestingDepth = 1;

        HtmlResourceManifest manifest = HtmlResourcePipeline.BuildManifest(
            "<style>.escaped\\{ { color:red }</style><p class='escaped{'>Body</p>",
            new HtmlResourcePipelineOptions { Limits = limits });

        Assert.Empty(manifest.Diagnostics);
    }

    [Fact]
    public void HtmlResourcePipeline_DoesNotLetEscapedClosingBracesHideCssNesting() {
        var limits = HtmlConversionLimits.UntrustedDefaults;
        limits.MaxCssNestingDepth = 2;
        const string css = ".outer{--escaped:\\};@media all{.inner{color:red}}}";

        OfficeLimitExceededException exception = Assert.Throws<OfficeLimitExceededException>(() =>
            HtmlResourcePipeline.BuildManifest(
                "<style>" + css + "</style>",
                new HtmlResourcePipelineOptions { Limits = limits }));

        Assert.Equal(HtmlConversionDiagnosticCodes.CssNestingDepthLimitExceeded, exception.Code);
    }

    [Fact]
    public void HtmlResourcePipeline_DoesNotCountBracesInsideUnquotedUrlsAsCssRuleBlocks() {
        var limits = HtmlConversionLimits.UntrustedDefaults;
        limits.MaxCssNestingDepth = 1;

        HtmlResourceManifest manifest = HtmlResourcePipeline.BuildManifest(
            "<style>.target{background:url(image{{name}}.png);color:red}</style>",
            new HtmlResourcePipelineOptions { Limits = limits });

        Assert.Empty(manifest.Diagnostics);
    }

    [Fact]
    public void HtmlResourcePipeline_DoesNotLetClosingBracesInsideUnquotedUrlsHideCssNesting() {
        var limits = HtmlConversionLimits.UntrustedDefaults;
        limits.MaxCssNestingDepth = 2;
        const string css = ".outer{background:url(image}}.png);@media all{.inner{color:red}}}";

        OfficeLimitExceededException exception = Assert.Throws<OfficeLimitExceededException>(() =>
            HtmlResourcePipeline.BuildManifest(
                "<style>" + css + "</style>",
                new HtmlResourcePipelineOptions { Limits = limits }));

        Assert.Equal(HtmlConversionDiagnosticCodes.CssNestingDepthLimitExceeded, exception.Code);
    }

    [Theory]
    [InlineData("\n")]
    [InlineData("\r")]
    [InlineData("\f")]
    public void HtmlResourcePipeline_DoesNotLetMalformedStringsHideCssNesting(string newline) {
        var limits = HtmlConversionLimits.UntrustedDefaults;
        limits.MaxCssNestingDepth = 2;
        string css = ".outer{content:\"unterminated" + newline + ";@media all{.inner{color:red}}}";

        OfficeLimitExceededException exception = Assert.Throws<OfficeLimitExceededException>(() =>
            HtmlResourcePipeline.BuildManifest(
                "<style>" + css + "</style>",
                new HtmlResourcePipelineOptions { Limits = limits }));

        Assert.Equal(HtmlConversionDiagnosticCodes.CssNestingDepthLimitExceeded, exception.Code);
    }

    [Theory]
    [InlineData("\\\n")]
    [InlineData("\\\r\n")]
    [InlineData("\\\f")]
    public void HtmlResourcePipeline_PreservesEscapedNewlinesInsideCssStrings(string escapedNewline) {
        var limits = HtmlConversionLimits.UntrustedDefaults;
        limits.MaxCssNestingDepth = 1;
        string css = ".target{content:\"line" + escapedNewline + "{{\";color:red}";

        HtmlResourceManifest manifest = HtmlResourcePipeline.BuildManifest(
            "<style>" + css + "</style>",
            new HtmlResourcePipelineOptions { Limits = limits });

        Assert.Empty(manifest.Diagnostics);
    }

    [Fact]
    public void HtmlConversionDocument_LoadStopsAtTheSharedCharacterBudgetAndRestoresTheStream() {
        byte[] bytes = Encoding.UTF8.GetBytes("<p>stream content</p>");
        using var stream = new MemoryStream(bytes);
        stream.Position = 3;

        OfficeLimitExceededException exception = Assert.Throws<OfficeLimitExceededException>(() =>
            HtmlConversionDocument.Load(stream, Options(limits => limits.MaxInputCharacters = 8)));

        Assert.Equal(HtmlRenderDiagnosticCodes.InputCharacterLimitExceeded, exception.Code);
        Assert.Equal(3, stream.Position);
    }

    [Fact]
    public void HtmlComputedStyles_IndexIrrelevantSelectorsWithoutChangingTheCascade() {
        string irrelevantRules = string.Concat(Enumerable.Range(0, 200).Select(index => ".unused" + index + "{color:red}"));
        var limits = HtmlConversionLimits.UntrustedDefaults;
        limits.MaxSelectorEvaluations = 8;
        HtmlConversionDocument document = HtmlConversionDocument.Parse(
            "<style>" + irrelevantRules + "#target{color:rgb(1, 2, 3)}</style><p id='target'>indexed</p>",
            new HtmlConversionDocumentOptions { Limits = limits, IncludeNormalizedHtml = false });

        Assert.Contains("rgba(1, 2, 3, 1)", document.StyleSummary.ColorValues);
    }

    [Fact]
    public void HtmlComputedStyles_KeepEscapedIdentifiersOnTheConservativeSelectorPath() {
        HtmlConversionDocument document = HtmlConversionDocument.Parse(
            "<style>#escaped\\:id{color:rgb(4, 5, 6)}</style><p id='escaped:id'>escaped</p>",
            new HtmlConversionDocumentOptions { IncludeNormalizedHtml = false });

        Assert.Contains("rgba(4, 5, 6, 1)", document.StyleSummary.ColorValues);
        Assert.Contains(
            HtmlComputedStyleEngine.Compute(document).Values,
            style => style.GetValue("color") == "rgba(4, 5, 6, 1)");
    }

    [Fact]
    public async Task HtmlConversionDocument_SerializesConcurrentLazySourceAnalysis() {
        HtmlConversionDocument document = HtmlConversionDocument.Parse(
            "<style>p{color:rgb(1,2,3)}</style><main><p>Concurrent</p><img src='data:image/png;base64,AQID'></main>");

        await Task.WhenAll(Enumerable.Range(0, 32).Select(index => Task.Run(() => {
            switch (index % 6) {
                case 0: _ = document.LogicalDocument; break;
                case 1: _ = document.StyleSummary; break;
                case 2: _ = document.ResourceManifest; break;
                case 3: _ = document.NormalizedHtml; break;
                case 4: _ = document.HtmlForConversion; break;
                default: _ = document.ResourcePlan; break;
            }
        })));

        Assert.Contains("Concurrent", document.HtmlForConversion, StringComparison.Ordinal);
        Assert.NotEmpty(document.ResourceManifest.Resources);
    }

    [Fact]
    public void HtmlDiagnosticCatalog_CoversEverySharedConversionCode() {
        Assert.All(HtmlConversionDiagnosticCodes.All, code => Assert.True(HtmlDiagnosticCatalog.TryGet(code, out _), code));
    }

    private static HtmlConversionDocumentOptions Options(Action<HtmlConversionLimits> configure) {
        HtmlConversionLimits limits = HtmlConversionLimits.UntrustedDefaults;
        configure(limits);
        return new HtmlConversionDocumentOptions { Limits = limits };
    }
}
