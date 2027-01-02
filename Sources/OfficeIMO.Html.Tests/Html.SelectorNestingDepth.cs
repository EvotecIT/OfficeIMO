using OfficeIMO.Html;
using Xunit;

namespace OfficeIMO.Tests;

public partial class Html {
    private const string NestedSelectorUrlRule = "{background:url(https://example.test/a.png)}";
    private const string NestedSelectorVariableRule = "{--v:url(https://example.test/a.png);background:var(--v)}";

    // Running out of stack ends the process, so each of these would stop the test run rather than fail a test.
    [Theory]
    [InlineData(":is(", "p", ")", NestedSelectorUrlRule)]
    [InlineData(":is(", "p:hover", ")", NestedSelectorUrlRule)]
    [InlineData(":not(", "p:hover", ")", NestedSelectorUrlRule)]
    [InlineData(":is(", "p", ")", NestedSelectorVariableRule)]
    public void DeeplyNestedSelectorsAreRefused(string open, string inner, string close, string rule) {
        string css = NestSelector(open, inner, close, 8_000) + rule;

        foreach (Exception? exception in ReadOnASmallStack(css)) {
            var limit = Assert.IsType<OfficeLimitExceededException>(exception);
            Assert.Equal(nameof(HtmlConversionLimits.MaxCssNestingDepth), limit.LimitName);
        }
    }

    // Brackets in strings and URL tokens do not count as nesting in CSS, and closing ones must not hide any.
    [Theory]
    [InlineData("", ":is(\")\"", "p:hover", ")", "")]
    [InlineData("[title=\"", ":is(", "p:hover", ")", "\"]")]
    [InlineData("url(", ":is(", "p:hover", ")", ")")]
    [InlineData("", ":is(\\), ", "p:hover", ")", "")]
    public void BracketsInStringsAndUrlsDoNotHideSelectorNesting(string before, string open, string inner, string close, string after) {
        string selector = before + NestSelector(open, inner, close, 8_000) + after;

        foreach (string rule in new[] { NestedSelectorUrlRule, NestedSelectorVariableRule }) {
            // Refusing the document and ignoring the rule are both fine.
            foreach (Exception? exception in ReadOnASmallStack(selector + rule)) {
                if (exception != null) Assert.IsType<OfficeLimitExceededException>(exception);
            }
        }
    }

    [Theory]
    [InlineData("p", NestedSelectorUrlRule)]
    [InlineData("p:hover", NestedSelectorUrlRule)]
    [InlineData("p", NestedSelectorVariableRule)]
    public void ModeratelyNestedSelectorsStillFindTheirImage(string inner, string rule) {
        HtmlResourceManifest manifest = HtmlResourcePipeline.BuildManifest(
            "<style>" + NestSelector(":is(", inner, ")", 50) + rule + "</style><p>Text</p>");

        Assert.Single(manifest.Resources, resource => resource.Source == "https://example.test/a.png");
    }

    [Fact]
    public void ManySelectorFunctionsSideBySideAreNotNesting() {
        string selector = "p" + string.Concat(Enumerable.Repeat(":not(.a)", 2_000));
        HtmlResourceManifest manifest = HtmlResourcePipeline.BuildManifest(
            "<style>" + selector + NestedSelectorUrlRule + "</style><p>Text</p>");

        Assert.Single(manifest.Resources, resource => resource.Source == "https://example.test/a.png");
    }

    private static string NestSelector(string open, string inner, string close, int depth) =>
        string.Concat(Enumerable.Repeat(open, depth)) + inner + string.Concat(Enumerable.Repeat(close, depth));

    /// <summary>Builds the manifest and renders on a 1 MB stack, the default of a thread on Windows.</summary>
    private static Exception?[] ReadOnASmallStack(string css) {
        string html = "<style>" + css + "</style><p>Text</p>";
        var outcomes = new Exception?[2];
        var thread = new Thread(() => {
            outcomes[0] = Record.Exception(() => { HtmlResourcePipeline.BuildManifest(html); });
            outcomes[1] = Record.Exception(() => {
                HtmlRenderEngine.Render(HtmlConversionDocument.Parse(html), HtmlRenderRequest.Create(HtmlRenderIntentProfile.ScreenFullPage));
            });
        }, 1024 * 1024);
        thread.Start();
        thread.Join();
        return outcomes;
    }
}
