using OfficeIMO.Html;
using Xunit;

namespace OfficeIMO.Tests;

public partial class Html {
    // The images sit inside every var(), and none of those has a fallback that applies to them.
    [Theory]
    [InlineData("--a:", "var(--v ", 0)]
    [InlineData("background:", "var(--v ", 3_000)]
    [InlineData("background:", "var(--none,", 3_000)]
    public void ImagesInsideNestedVariablesAreReadOnce(string property, string variable, int expected) {
        const int count = 3_000;
        string css = "p{--v:1;" + property + string.Concat(Enumerable.Repeat(variable, count))
            + string.Concat(Enumerable.Repeat("url(https://example.test/a.png)", count)) + new string(')', count) + "}";

        HtmlResourceManifest manifest = ReadCustomPropertyCss(css);

        Assert.Equal(expected, manifest.Resources.Count);
    }

    [Theory]
    [InlineData("--a:", "1")]
    [InlineData("--a:", "url(a)")]
    [InlineData("--a:(", "1")]
    public void APropertyNameRepeatedInItsOwnValueIsOneDeclaration(string name, string part) {
        const int count = 50_000;
        string css = "p{" + string.Concat(Enumerable.Repeat(name, count)) + string.Concat(Enumerable.Repeat(part, count)) + "}";

        Assert.Empty(ReadCustomPropertyCss(css).Resources);
    }

    [Theory]
    [InlineData("p{--a:url(https://example.test/a.png);background:var(--a)}", "a")]
    [InlineData("p{--a:--a:url(https://example.test/a.png);background:var(--a)}", "a")]
    [InlineData("p{--a:url(https://example.test/a.png) --a:1;background:var(--a)}", "a")]
    [InlineData("p{--a:url(https://example.test/a.png);--a:url(https://example.test/b.png);background:var(--a)}", "b")]
    [InlineData("p{--a:var(--none,url(https://example.test/a.png));background:var(--a)}", "a")]
    [InlineData("p{--b:url(https://example.test/b.png);--a:var(--b,url(https://example.test/a.png));background:var(--a)}", "b")]
    [InlineData("p{--b:url(https://example.test/b.png);background:var(--b,url(https://example.test/a.png))}", "b")]
    [InlineData("p{--b:url(https://example.test/b.png);background:var(--none,var(--b,url(https://example.test/a.png)))}", "b")]
    [InlineData("p{--b:1;background:var(--b,1),url(https://example.test/a.png)}", "a")]
    public void CustomPropertyImagesAndFallbacksAreStillFound(string css, string expected) {
        HtmlResourceManifest manifest = ReadCustomPropertyCss(css);

        Assert.Equal(new[] { "https://example.test/" + expected + ".png" }, manifest.Resources.Select(resource => resource.Source));
    }

    private static HtmlResourceManifest ReadCustomPropertyCss(string css) =>
        HtmlResourcePipeline.BuildManifest("<style>" + css + "</style><p>Text</p>");
}
