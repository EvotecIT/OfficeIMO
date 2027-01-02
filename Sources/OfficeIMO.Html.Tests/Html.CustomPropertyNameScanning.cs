using OfficeIMO.Html;
using Xunit;

namespace OfficeIMO.Tests;

public partial class Html {
    [Theory]
    [InlineData("\u00e9", 40)]
    [InlineData("\\aaaaaa", 20)]
    [InlineData("-", 200_000)]
    public void ACustomPropertyNameWithoutAColonIsReadOnce(string part, int count) {
        string name = "--" + string.Concat(Enumerable.Repeat(part, count));
        string html = "<style>p{" + name + ";--image:url(https://example.test/a.png);background:var(--image)}</style>"
            + "<p style=\"" + name + "\">Text</p>";

        HtmlResourceManifest manifest = HtmlResourcePipeline.BuildManifest(html);

        Assert.Contains(manifest.Resources, resource => resource.Source == "https://example.test/a.png");
    }

    [Theory]
    [InlineData("--\u00e9t\u00e9:", "--\u00e9t\u00e9")]
    [InlineData("--\\e9 t\\e9 :", "--\u00e9t\u00e9")]
    [InlineData("--a--b :", "--a--b")]
    [InlineData("--a/* note */:", "--a")]
    [InlineData("--unused;--a:", "--a")]
    public void CustomPropertyNamesResolveToTheirImage(string declaration, string name) {
        HtmlResourceManifest manifest = HtmlResourcePipeline.BuildManifest(
            "<style>p{" + declaration + "url(https://example.test/a.png);background:var(" + name + ")}</style><p>Text</p>");

        Assert.Contains(manifest.Resources, resource => resource.Source == "https://example.test/a.png"
            && resource.Kind == HtmlResourceKind.Image);
    }
}
