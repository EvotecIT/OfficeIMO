using OfficeIMO.Html;
using Xunit;

namespace OfficeIMO.Tests;

public sealed class HtmlNormalizedCssAddressTests {
    /// <summary>Browsers request each address below, so a policy that blocks it has to see it.</summary>
    [Theory]
    // Quotes in comments and strings that a line break ends do not start a string.
    [InlineData("/* ' */a{background:url(https://blocked.test/1)}/* ' */")]
    [InlineData("/* ' */@import 'https://blocked.test/1';")]
    [InlineData("b{x:'\n}a{background:url(https://blocked.test/1)}")]
    // What is still open where the text ends counts as closed.
    [InlineData("a{background:url(https://blocked.test/1")]
    [InlineData("a{background:url('https://blocked.test/1")]
    [InlineData("a{background:url('https://blocked.test/1'")]
    [InlineData("a{background:image-set('https://blocked.test/1' 1x")]
    [InlineData("@import url('https://blocked.test/1")]
    [InlineData("@import 'https://blocked.test/1")]
    // Function names can hold escapes, and strings in image-set are addresses, also through a variable.
    [InlineData("a{background:\\000069 mage-set('https://blocked.test/1' 1x)}")]
    [InlineData("a{background:image-set(/*)*/'https://blocked.test/1' 1x)}")]
    [InlineData("a{--x:'https://blocked.test/1';background:image-set(var(--x) 1x)}")]
    // A browser that looks ahead requests this address although the rule is not valid.
    [InlineData("@import @\\69mport 'https://blocked.test/1';")]
    public void ABlockedAddressDoesNotStayInAStylesheet(string css) {
        var blocked = HtmlUrlPolicy.CreateWebResourceProfile();
        blocked.ResolvedUrlTransform = _ => null;
        string once = Normalize(css, blocked);

        Assert.DoesNotContain("blocked.test", once, StringComparison.Ordinal);
        Assert.Equal(once, Normalize(once, blocked));
        // An allowed address stays, except in the rule that is not valid and does nothing.
        Assert.Equal(!css.StartsWith("@import @", StringComparison.Ordinal),
            Normalize(css, HtmlUrlPolicy.CreateWebResourceProfile()).Contains("blocked.test/1", StringComparison.Ordinal));

        static string Normalize(string css, HtmlUrlPolicy policy) {
            string html = HtmlNormalizer.Normalize("<style>" + css + "</style><p>a</p>",
                new HtmlNormalizationOptions { BodyContentsOnly = false, PreserveStyleElements = true, ResourceUrlPolicy = policy });
            int start = html.IndexOf("<style>", StringComparison.Ordinal) + 7;
            return html.Substring(start, html.IndexOf("</style>", StringComparison.Ordinal) - start);
        }
    }

    [Fact]
    public void AddressesThatStayKeepTheirText() {
        const string html = "<svg><rect fill=\"url(#a)\" mask=\"url(https://blocked.test/m#a)\"></rect></svg><p style=\"--note:'See: this';content:'https://shown.test/'\">a</p>";
        var blocked = HtmlUrlPolicy.CreateWebResourceProfile();
        blocked.ResolvedUrlTransform = _ => null;

        string normalized = HtmlNormalizer.Normalize(html, new HtmlNormalizationOptions { ResourceUrlPolicy = blocked });

        Assert.Contains("fill=\"url(#a)\"", normalized, StringComparison.Ordinal);
        Assert.Contains("See: this", normalized, StringComparison.Ordinal);
        Assert.Contains("https://shown.test/", normalized, StringComparison.Ordinal);
        Assert.DoesNotContain("blocked.test", normalized, StringComparison.Ordinal);
    }

    [Theory]
    [InlineData("url(\\23 a)", true)]
    [InlineData("url(' #a')", true)]
    [InlineData("url('\\a0 #a')", false)]
    [InlineData("url(\\a0 #a)", false)]
    [InlineData("url(\u00a0#a)", false)]
    public void OnlyFragmentsOfThePageItselfSkipTheResourcePolicy(string cursor, bool kept) {
        HtmlUrlPolicy policy = HtmlUrlPolicy.CreateWebResourceProfile();
        policy.ResolvedUrlTransform = _ => null;

        string normalized = HtmlNormalizer.Normalize("<svg><rect cursor=\"" + cursor + ", auto\"></rect></svg>",
            new HtmlNormalizationOptions { ResourceUrlPolicy = policy });

        Assert.Equal(kept, normalized.Contains("#a", StringComparison.Ordinal) || normalized.Contains("23 a", StringComparison.Ordinal));
    }

    [Theory]
    [InlineData("url('\\a0 #a')")]
    [InlineData("url('\u00a0#a')")]
    [InlineData("url(\u00a0#a)")]
    public void AnAllowedAddressKeepsItsNoBreakSpace(string cursor) {
        string normalized = HtmlNormalizer.Normalize("<svg><rect cursor=\"" + cursor + ", auto\"></rect></svg>",
            new HtmlNormalizationOptions { ResourceUrlPolicy = HtmlUrlPolicy.CreateWebResourceProfile() });

        Assert.Contains("%C2%A0#a", normalized, StringComparison.Ordinal);
    }

    [Theory]
    [InlineData("file", true)]
    [InlineData("data", false)]
    public void NetworkPathsNeedTheFileScheme(string allowedScheme, bool allowed) {
        foreach (bool protocolRelative in new[] { true, false }) {
            var policy = new HtmlUrlPolicy { DisallowFileUrls = false, AllowProtocolRelativeUrls = protocolRelative, RestrictUrlSchemes = true };
            policy.AllowedUrlSchemes.Clear();
            policy.AllowedUrlSchemes.Add(allowedScheme);

            string resolved = HtmlUrlPolicyEvaluator.ResolveUrl(@"\\server.example\share\a.png", new Uri("file:///C:/pages/page.html"), policy);

            Assert.Equal(allowed ? @"\\server.example\share\a.png" : string.Empty, resolved);
        }
    }

    [Theory]
    [InlineData("a.png", "file:///C:/pages/page.html", true)]
    [InlineData("file:///C:/pages/a.png", "file:///C:/pages/page.html", true)]
    [InlineData("a.png", "https://pages.example/page.html", false)]
    [InlineData("a.png", null, false)]
    public void ATransformCanNameANetworkPathBesideAFile(string address, string? page, bool allowed) {
        var policy = new HtmlUrlPolicy {
            DisallowFileUrls = false, AllowProtocolRelativeUrls = false, ResolvedUrlTransform = _ => @"\\server.example\share\a.png"
        };

        string resolved = HtmlUrlPolicyEvaluator.ResolveUrl(address, page == null ? null : new Uri(page), policy);

        Assert.Equal(allowed ? @"\\server.example\share\a.png" : string.Empty, resolved);
    }

    [Fact]
    public void EscapesAndQuotesInAnAddressAreKept() {
        const string html = "<style>@import \"https://shown.test/a.css?name='dark'\";</style><svg><rect fill=\"url(\\23 a)\"></rect></svg>";

        string normalized = HtmlNormalizer.Normalize(html,
            new HtmlNormalizationOptions { BodyContentsOnly = false, PreserveStyleElements = true, ResourceUrlPolicy = HtmlUrlPolicy.CreateWebResourceProfile() });

        Assert.Contains("https://shown.test/a.css?name='dark'\"", normalized, StringComparison.Ordinal);
        Assert.Contains("url(\\23 a)", normalized, StringComparison.Ordinal);
    }

    [Theory]
    [InlineData("<svg><style>&lt;/style&gt;&lt;img src=x&gt;</style></svg>")]
    [InlineData("<xmp>a <b>c</b></xmp>")]
    [InlineData("<pre>\n\na</pre>")]
    public void TextStaysTextWhenTheOutputIsReadAgain(string html) {
        var options = new HtmlNormalizationOptions { PreserveStyleElements = true };
        string once = HtmlNormalizer.Normalize(html, options);

        Assert.Equal(once, HtmlNormalizer.Normalize(once, options));
        Assert.DoesNotContain("<img", once, StringComparison.Ordinal);
        Assert.DoesNotContain("<b>", once, StringComparison.Ordinal);
    }
}
