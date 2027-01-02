using OfficeIMO.Html;
using Xunit;

namespace OfficeIMO.Tests;

public partial class Html {
    private const string SelectorImageRule = "{background:url(https://example.test/a.png)}";

    // Each of these reaches the same elements in a great many ways. Matching must not try them all.
    [Theory]
    [InlineData(".none div div div div div div div div div div div div")]
    [InlineData(".none ~ p ~ p ~ p ~ p ~ p ~ p ~ p ~ p ~ p ~ p")]
    [InlineData("*:has(*:has(*:has(*:has(*:has(*:has(.none))))))")]
    [InlineData("div:has(div div div div div div div div .none)")]
    [InlineData("p:nth-child(n of .none ~ p ~ p ~ p ~ p ~ p ~ p ~ p)")]
    [InlineData(".none div div div div div div div div:lang(\"en\")")]
    public void SelectorsMatchWithinTheEvaluationLimit(string selector) {
        string html = "<style>" + selector + SelectorImageRule + "</style>" + string.Concat(Enumerable.Repeat("<div>", 60))
            + string.Concat(Enumerable.Repeat("<p>Text</p>", 60)) + string.Concat(Enumerable.Repeat("</div>", 60));
        HtmlResourcePipelineOptions options = LimitSelectorEvaluations(500_000);

        Assert.Empty(HtmlResourcePipeline.BuildManifest(html, options).Resources);
        HtmlComputedStyleEngine.Compute(HtmlDocumentParser.ParseDocument(html), options);
    }

    // The subject of the first selector has more classes than the parser accepts, so the provider matches it.
    [Theory]
    [InlineData(1_100, "{background:url(a.png)}")]
    [InlineData(0, "{background:url(a.png)}")]
    [InlineData(0, "{--a:url(a.png);background:var(--a)}")]
    public void SelectorWorkBeyondTheEvaluationLimitIsRefused(int classes, string rule) {
        string html = "<style>.none" + string.Concat(Enumerable.Repeat(" div", 60)) + string.Concat(Enumerable.Repeat(".z", classes)) + rule + "</style>"
            + string.Concat(Enumerable.Repeat("<div class=z>", 100)) + "Text" + string.Concat(Enumerable.Repeat("</div>", 100));

        var exception = Assert.Throws<OfficeLimitExceededException>(() => HtmlResourcePipeline.BuildManifest(html, LimitSelectorEvaluations(2_000)));

        Assert.Equal(nameof(HtmlConversionLimits.MaxSelectorEvaluations), exception.LimitName);
    }

    [Fact]
    public void ResolvingManyVariablesForManyElementsCountsAgainstTheEvaluationLimit() {
        string html = "<style>:root{--a:url(a.png)}" + string.Concat(Enumerable.Range(0, 100).Select(index => "p:not(.a" + index + "){background:var(--a)}")) + "</style>"
            + string.Concat(Enumerable.Repeat("<p>Text</p>", 100));

        Assert.NotEmpty(HtmlResourcePipeline.BuildManifest(html).Resources);
        var exception = Assert.Throws<OfficeLimitExceededException>(() => HtmlResourcePipeline.BuildManifest(html, LimitSelectorEvaluations(5_000)));

        Assert.Equal(nameof(HtmlConversionLimits.MaxSelectorEvaluations), exception.LimitName);
    }

    // Matching recurses once for each compound, on whatever stack its caller has.
    [Theory]
    [InlineData(1, 8_000)]
    [InlineData(8, 1_000)]
    [InlineData(1, 600)]
    public void SelectorsLongerThanMatchingCanFollowAreRefused(int levels, int combinators) {
        foreach (Exception? exception in MatchChainOnASmallStack(levels, combinators, classes: 1)) {
            var limit = Assert.IsType<OfficeLimitExceededException>(exception);
            Assert.Equal(nameof(HtmlConversionLimits.MaxCssNestingDepth), limit.LimitName);
        }
    }

    // With more classes than the parser accepts, the provider matches the selector.
    [Theory]
    [InlineData(2, 500, 1)]
    [InlineData(1, 500, 1_100)]
    public void LongSelectorsThatMatchingCanFollowNeedLittleStack(int levels, int combinators, int classes) {
        Assert.All(MatchChainOnASmallStack(levels, combinators, classes), Assert.Null);
    }

    private static Exception?[] MatchChainOnASmallStack(int levels, int combinators, int classes) {
        string selector = "p";
        for (int level = 0; level < levels; level++) selector = ":is(" + selector + ")" + string.Concat(Enumerable.Repeat("+p", combinators));
        return ReadOnASmallStack(selector + "+p" + string.Concat(Enumerable.Repeat(".z", classes)) + SelectorImageRule + "</style>"
            + string.Concat(Enumerable.Repeat("<p></p>", 9_000)) + "<p class=z></p><style>");
    }

    [Theory]
    [InlineData(8_000, 1, nameof(HtmlConversionLimits.MaxCssNestingDepth))]
    [InlineData(12, 30, nameof(HtmlConversionLimits.MaxSelectorEvaluations))]
    public void ColumnCombinatorsCountLikeOtherCombinators(int combinators, int rows, string limitName) {
        string css = ".none" + string.Concat(Enumerable.Repeat("||td", combinators)) + SelectorImageRule + "</style><table>"
            + string.Concat(Enumerable.Repeat("<tr><td>Text</td></tr>", rows)) + "</table><style>";

        foreach (Exception? exception in ReadOnASmallStack(css)) Assert.Equal(limitName, Assert.IsType<OfficeLimitExceededException>(exception).LimitName);
    }

    [Theory]
    [InlineData("td||td")]
    [InlineData("td || td")]
    public void ColumnCombinatorsStillFindTheirCells(string selector) {
        Assert.Single(HtmlResourcePipeline.BuildManifest("<style>" + selector + SelectorImageRule + "</style><table><tr><td>Text</td></tr></table>").Resources);
    }

    // The space that ends a hexadecimal escape is part of the name, not a combinator.
    [Fact]
    public void EscapesDoNotCountTowardsTheLengthOfASelector() {
        string html = "<style>p" + string.Concat(Enumerable.Repeat(".\\7a z", 1_100)) + SelectorImageRule + "</style><p class=zz>Text</p>";

        Assert.Single(HtmlResourcePipeline.BuildManifest(html).Resources);
    }

    [Fact]
    public void ElementsShareTheVariablesOfTheStyleAttributesAroundThem() {
        string html = "<style>:root{--a:none}p{background:var(--a)}</style><div style='--a:url(a.png);--b:url(b.png)'><p></p>"
            + "<div style='--a:var(--b)'><p></p><p style='--b:url(c.png)'></p></div></div>";

        HtmlResourceManifest manifest = HtmlResourcePipeline.BuildManifest(html);

        Assert.Equal(new[] { "a.png", "b.png", "c.png" }, manifest.Resources.Select(resource => resource.Source).Distinct().OrderBy(source => source));
    }

    [Theory]
    [InlineData(".col-\\31 2", "col-12")]
    [InlineData(".a\\+b", "a+b")]
    public void EscapedClassNamesFindTheirElements(string selector, string className) {
        string html = "<style>" + selector + "{background:url(a.png);color:red}</style><div class='" + className + "'>Text</div>";
        var document = HtmlDocumentParser.ParseDocument(html);

        Assert.Single(HtmlResourcePipeline.BuildManifest(html).Resources);
        Assert.Equal("rgba(255, 0, 0, 1)", HtmlComputedStyleEngine.Compute(document)[document.QuerySelector("div")!].GetValue("color"));
    }

    [Fact]
    public void EmbeddedDocumentsShareTheEvaluationLimitOfTheirPage() {
        string frame = "<iframe srcdoc=\"<style>" + string.Concat(Enumerable.Range(0, 20).Select(index => "p[a='" + index + "']{background:url(a.png)}"))
            + "</style>" + string.Concat(Enumerable.Repeat("<p>Text</p>", 20)) + "\"></iframe>";

        HtmlResourcePipeline.BuildManifest(frame, LimitSelectorEvaluations(2_000));
        var exception = Assert.Throws<OfficeLimitExceededException>(
            () => HtmlResourcePipeline.BuildManifest(string.Concat(Enumerable.Repeat(frame, 20)), LimitSelectorEvaluations(2_000)));

        Assert.Equal(nameof(HtmlConversionLimits.MaxSelectorEvaluations), exception.LimitName);
    }

    [Fact]
    public void ResourceDiscoveryStopsWhenItsCallerIsCancelled() {
        var document = HtmlDocumentParser.ParseDocument("<style>p" + SelectorImageRule + "</style><p>Text</p>");
        using var cancellation = new CancellationTokenSource();
        cancellation.Cancel();

        Assert.ThrowsAny<OperationCanceledException>(() => HtmlResourcePipeline.BuildManifest(document,
            new HtmlResourcePipelineOptions { CancellationToken = cancellation.Token }));
    }

    [Theory]
    [InlineData("section:has(img)", "a,b")]
    [InlineData("section:has(> img)", "a")]
    [InlineData("section:has(+ section)", "a,b")]
    [InlineData("section:has(~ #c)", "a,b")]
    [InlineData("section:has(+ section > div img)", "a")]
    [InlineData("section:has(.none, > div)", "b")]
    [InlineData("section:has(div > img)", "b")]
    [InlineData("section:not(:has(img))", "c")]
    [InlineData("section:has(div:has(img))", "b")]
    [InlineData("section:nth-child(1 of .x)", "b")]
    [InlineData("section:nth-last-child(2 of .x, #a)", "b")]
    [InlineData("section:nth-child(even of section)", "b")]
    public void SelectorsThatTakeSelectorsMatchTheirElements(string selector, string expected) {
        var document = HtmlDocumentParser.ParseDocument("<style>" + selector + "{color:red}</style>"
            + "<main><section id=a><img></section><section id=b class=x><div><img></div></section><section id=c class=x><p>Text</p></section></main>");
        var styles = HtmlComputedStyleEngine.Compute(document);

        IEnumerable<string?> matched = document.QuerySelectorAll("section")
            .Where(element => styles[element].GetValue("color") == "rgba(255, 0, 0, 1)").Select(element => element.Id);

        Assert.Equal(expected, string.Join(",", matched));
    }

    private static HtmlResourcePipelineOptions LimitSelectorEvaluations(long evaluations) {
        HtmlConversionLimits limits = HtmlConversionLimits.Default.Clone();
        limits.MaxSelectorEvaluations = evaluations;
        return new HtmlResourcePipelineOptions { Limits = limits };
    }
}
