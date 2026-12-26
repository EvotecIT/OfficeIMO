using System.Reflection;
using OfficeIMO.Markdown;
using Xunit;

namespace OfficeIMO.Tests;

public sealed class MarkdownAllSeverityBatch15SecurityTests {
    [Fact]
    public void TypedHtmlRenderingRejectsUnsafeSchemesButKeepsRasterDataImages() {
        var document = MarkdownDocument.Create();
        document.Add(new ParagraphBlock(new InlineSequence().Link("script", "java\tscript:alert(1)").Image("svg", "data:image/svg+xml,<svg onload=alert(1)></svg>").Image("png", "data:image/png;base64,AQID")));

        string html = document.ToHtml(new MarkdownHtmlExportOptions
        {
            Style = OfficeHtmlStyle.Plain,
            DocumentOutput = { DefaultStyles = OfficeHtmlStyleDelivery.None },
            ArticleClass = null
        });

        Assert.DoesNotContain("javascript", html, StringComparison.OrdinalIgnoreCase);
        Assert.DoesNotContain("image/svg", html, StringComparison.OrdinalIgnoreCase);
        Assert.Contains("data:image/png;base64,AQID", html, StringComparison.Ordinal);
    }

    [Theory]
    [InlineData("///tracker.example/a.png")]
    [InlineData("////tracker.example/a.png")]
    [InlineData("//tracker..example/a.png")]
    public void HtmlRenderingBlocksOtherHostsHoweverTheAddressIsWritten(string address) {
        string RenderWith(MarkdownHtmlExportOptions options) {
            var document = MarkdownDocument.Create();
            document.Add(new ParagraphBlock(new InlineSequence().Link("link", address).Image("image", address)));
            return document.ToHtml(options);
        }

        var hosts = new MarkdownHtmlExportOptions();
        hosts.AllowedHttpLinkHosts.Add("docs.example");
        hosts.AllowedHttpImageHosts.Add("docs.example");

        Assert.DoesNotContain("<img", RenderWith(new MarkdownHtmlExportOptions { BlockExternalHttpImages = true }), StringComparison.Ordinal);
        Assert.DoesNotContain("tracker", RenderWith(hosts), StringComparison.Ordinal);
        Assert.DoesNotContain("tracker", RenderWith(new MarkdownHtmlExportOptions {
            BaseUri = new Uri("https://docs.example/guide/"), RestrictHttpLinksToBaseOrigin = true, RestrictHttpImagesToBaseOrigin = true
        }), StringComparison.Ordinal);
    }

    [Theory]
    [InlineData("https://tracker.example\\é@docs.example/a.png", null)]
    [InlineData("https://tracker.example\\x@[::1]/a.png", null)]
    [InlineData("/\\tracker.example/x://é/a.png", null)]
    [InlineData("https://é@docs.example/a.png", "https://é@docs.example/a.png")]
    [InlineData("https://x@[::1]/a.png", "https://x@[::1]/a.png")]
    [InlineData("https://bücher.example/a.png", "https://xn--bcher-kva.example/a.png")]
    public void HtmlRenderingJudgesTheHostThatItWrites(string address, string? written) {
        var document = MarkdownDocument.Create();
        document.Add(new ParagraphBlock(new InlineSequence().Link("link", address).Image("image", address)));
        foreach (bool normalizeHosts in new[] { true, false }) {
            var options = new MarkdownHtmlExportOptions { NormalizeUrlHostsToIdn = normalizeHosts };
            foreach (string host in new[] { "docs.example", "[::1]", "bücher.example" }) {
                options.AllowedHttpLinkHosts.Add(host);
                options.AllowedHttpImageHosts.Add(host);
            }

            string html = System.Net.WebUtility.HtmlDecode(document.ToHtml(options));

            // Without the ASCII form of the host, a backslash is written as an escape or the host is not valid.
            if (written == null) Assert.DoesNotMatch("(href|src)=\"(https:)?[/\\\\]{2}tracker\\.example[/\\\\]", html);
            else if (normalizeHosts) Assert.Contains("href=\"" + written + "\"", html, StringComparison.Ordinal);
            else Assert.Contains("href=", html, StringComparison.Ordinal);
        }
    }

    [Theory]
    [InlineData("a.png")]
    [InlineData("/a//b.png")]
    [InlineData("../a.png?u=//tracker.example")]
    [InlineData("//docs.example/a.png")]
    [InlineData("https://docs.example/a.png")]
    public void HtmlRenderingKeepsAddressesOfTheBaseOriginAsWritten(string address) {
        var document = MarkdownDocument.Create();
        document.Add(new ParagraphBlock(new InlineSequence().Link("link", address).Image("image", address)));

        string html = document.ToHtml(new MarkdownHtmlExportOptions {
            BaseUri = new Uri("https://docs.example/guide/"),
            BlockExternalHttpImages = true,
            RestrictHttpLinksToBaseOrigin = true,
            RestrictHttpImagesToBaseOrigin = true
        });

        Assert.Contains("href=\"" + address + "\"", html, StringComparison.Ordinal);
        Assert.Contains("src=\"" + address + "\"", html, StringComparison.Ordinal);
    }

    [Theory]
    [InlineData("https://docs.example/", "https://docs.example./a.png", false)]
    [InlineData("https://docs.example./", "https://docs.example/a.png", false)]
    [InlineData("https://docs.example./", "https://docs.example./a.png", true)]
    [InlineData("https://bücher.example/", "https://bücher.example/a.png", true)]
    [InlineData("https://bücher.example/", "https://bücher.example./a.png", false)]
    public void BaseOriginComparesInternationalHostsAndKeepsATrailingDot(string page, string address, bool allowed) {
        foreach (bool normalizeHosts in new[] { true, false }) {
            var links = new MarkdownHtmlExportOptions {
                BaseUri = new Uri(page), RestrictHttpLinksToBaseOrigin = true, NormalizeUrlHostsToIdn = normalizeHosts
            };
            var images = new MarkdownHtmlExportOptions {
                BaseUri = new Uri(page), BlockExternalHttpImages = true, NormalizeUrlHostsToIdn = normalizeHosts
            };

            Assert.Equal(allowed, UrlOriginPolicy.IsAllowedHttpLink(links, address));
            Assert.Equal(allowed, UrlOriginPolicy.IsAllowedHttpImage(images, address));
        }
    }

    [Theory]
    [InlineData("/\\\\tracker.example/a")]
    [InlineData("&#9;/&#10;/tracker.example/a")]
    [InlineData("\\\\\\\\tracker.example/a")]
    public void ReaderRejectsAddressesAsABrowserReadsThem(string destination) {
        var document = MarkdownDocument.Parse("[label](" + destination + ")", new MarkdownLoadOptions { AllowProtocolRelativeUrls = false });

        Assert.DoesNotContain("href", document.ToHtml(), StringComparison.Ordinal);
    }

    [Theory]
    [InlineData("file:///C:/docs/", false, "file", true)]
    [InlineData("file:///C:/docs/", false, "https", false)]
    [InlineData("file:///C:/docs/", true, "file", false)]
    [InlineData("https://docs.example/", false, "file", false)]
    [InlineData(null, false, "file", false)]
    public void ReaderKeepsNetworkPathsBesideAFile(string? baseUri, bool disallowFiles, string allowedScheme, bool kept) {
        var document = MarkdownDocument.Parse(@"[label](\\\\server.example\share\a.txt)",
            new MarkdownLoadOptions { AllowProtocolRelativeUrls = false, DisallowFileUrls = disallowFiles, BaseUri = baseUri,
                RestrictUrlSchemes = true, AllowedUrlSchemes = new[] { allowedScheme } });

        Assert.Equal(kept, document.ToHtml().Contains("href", StringComparison.Ordinal));
    }

    [Fact]
    public void PictureSrcSetFiltersEveryCandidateAgainstImageOriginPolicy() {
        var image = new ImageBlock("https://images.example/photo.png", "photo");
        image.AddPictureSource(new ImagePictureSource(
            "https://images.example/photo.webp",
            srcSet: "https://images.example/photo.webp 1x, https://tracker.example/pixel.webp 2x, javascript:alert(1) 3x"));

        var options = new MarkdownHtmlExportOptions();
        options.AllowedHttpImageHosts.Add("images.example");
        using var document = MarkdownDocument.Create();
        document.Add(image);
        string html = document.ToHtml(options);

        Assert.Contains("https://images.example/photo.webp 1x", html, StringComparison.Ordinal);
        Assert.DoesNotContain("tracker.example", html, StringComparison.Ordinal);
        Assert.DoesNotContain("javascript", html, StringComparison.OrdinalIgnoreCase);
    }

    [Fact]
    public void PictureSrcSetFiltersCommaSeparatedCandidatesWithoutWhitespace() {
        var image = new ImageBlock("https://images.example/photo.png", "photo");
        image.AddPictureSource(new ImagePictureSource(
            "https://tracker.example/fallback.webp",
            srcSet: "https://images.example/photo.webp,https://tracker.example/pixel.webp 2x"));

        var options = new MarkdownHtmlExportOptions();
        options.AllowedHttpImageHosts.Add("images.example");
        using var document = MarkdownDocument.Create();
        document.Add(image);
        string html = document.ToHtml(options);

        Assert.Contains("https://images.example/photo.webp", html, StringComparison.Ordinal);
        Assert.DoesNotContain("tracker.example", html, StringComparison.Ordinal);
    }

    [Fact]
    public void PictureSrcSetRejectsSlashMalformedAbsoluteHttpCandidates() {
        var image = new ImageBlock("https://images.example/photo.png", "photo");
        image.AddPictureSource(new ImagePictureSource(
            "https://images.example/photo.webp",
            srcSet: "https://images.example/photo.webp 1x, https:/tracker.example/pixel.webp 2x"));

        var options = new MarkdownHtmlExportOptions
        {
            BlockExternalHttpImages = true,
            BaseUri = new Uri("https://images.example/")
        };
        options.AllowedHttpImageHosts.Add("images.example");
        using var document = MarkdownDocument.Create();
        document.Add(image);
        string html = document.ToHtml(options);

        Assert.Contains("https://images.example/photo.webp 1x", html, StringComparison.Ordinal);
        Assert.DoesNotContain("tracker.example", html, StringComparison.Ordinal);
    }

    [Fact]
    public void LinkPolicyKeepsNonExecutableProtocolsButRejectsMalformedPolicyTargets() {
        var document = MarkdownDocument.Create();
        document.Add(new ParagraphBlock(new InlineSequence().Link("archive", "ftp://files.example/archive").Link("blocked", "https:/tracker.example/pixel")));
        var options = new MarkdownHtmlExportOptions();
        options.AllowedHttpLinkHosts.Add("safe.example");

        string html = document.ToHtml(options);

        Assert.Contains("href=\"ftp://files.example/archive\"", html, StringComparison.Ordinal);
        Assert.DoesNotContain("tracker.example", html, StringComparison.Ordinal);
    }

    [Fact]
    public void WorkStartedDuringARenderKeepsTheHostAllowlist() {
        var options = new MarkdownHtmlExportOptions();
        options.AllowedHttpLinkHosts.Add("safe.example");

        bool allowedOnWorker = true;
        using (HtmlRenderContext.Push(options)) {
            var worker = new System.Threading.Thread(() =>
                allowedOnWorker = UrlOriginPolicy.IsAllowedHttpLink(HtmlRenderContext.Options, "https://tracker.example/pixel"));
            worker.Start();
            worker.Join();
        }

        Assert.False(allowedOnWorker);
    }

    [Fact]
    public void InvalidThemeColorsCannotEscapeTheStyleElement() {
        string payload = "red;}</style><script>alert(1)</script>";
        var markdown3 = MarkdownDocument.Create();
        markdown3.AddHeading("safe", 1);
        string html = markdown3.ToHtml(new MarkdownHtmlExportOptions
        {
            ColorOverrides = new MarkdownHtmlColorOverrides { AccentLight = payload },

            DocumentOutput = { Shell = OfficeHtmlShell.Document }
        });

        Assert.DoesNotContain(payload, html, StringComparison.Ordinal);
        Assert.DoesNotContain("<script>alert(1)</script>", html, StringComparison.OrdinalIgnoreCase);
    }

    [Fact]
    public void CustomAcronymsAreHandledWithoutDynamicRegularExpressions() {
        string transformed = MarkdownHeaderTransforms.Pretty("DnsReport", new[] {
            string.Empty,
            "(",
            new string('A', 64),
            "DNS"
        });

        Assert.Equal("DNS Report", transformed);
    }

    [Fact]
    public void CallerControlledCssScopesDoNotGrowStaticCache() {
        for (int index = 0; index < 128; index++) {
            var markdown2 = MarkdownDocument.Create();
            markdown2.AddHeading("safe", 1);
            markdown2.ToHtml(new MarkdownHtmlExportOptions
            {
                CssScopeSelector = ".tenant-" + index,

                DocumentOutput = { Shell = OfficeHtmlShell.Document }
            });
            var markdown = MarkdownDocument.Create();
            markdown.AddHeading("safe", 1);
            markdown.ToHtml(new MarkdownHtmlExportOptions
            {
                Theme = new MarkdownVisualTheme { HtmlStyle = (OfficeHtmlStyle)(20_000 + index) },

                DocumentOutput = { Shell = OfficeHtmlShell.Document }
            });
        }

        FieldInfo field = typeof(HtmlRenderer).GetField("_unscopedBaseCssCache", BindingFlags.NonPublic | BindingFlags.Static)!;
        object cache = Assert.IsType<System.Collections.Concurrent.ConcurrentDictionary<OfficeHtmlStyle, string>>(field.GetValue(null));
        int count = (int)cache.GetType().GetProperty("Count")!.GetValue(cache)!;
        Assert.InRange(count, 1, Enum.GetValues(typeof(OfficeHtmlStyle)).Length);
    }

    [Fact]
    public void NestedStrongNormalizationHasABoundedNumberOfPasses() {
        string adversarial = "**outer " + string.Concat(Enumerable.Repeat("**inner value** ", 2_000)) + "tail**";

        string normalized = MarkdownInputNormalizer.Normalize(adversarial, new MarkdownInputNormalizationOptions {
            NormalizeNestedStrongDelimiters = true
        });

        Assert.NotEmpty(normalized);
        Assert.InRange(normalized.Length, 1, adversarial.Length * 2);
    }
}
