using OfficeIMO.Html;
using Xunit;

namespace OfficeIMO.Tests;

public partial class Html {
    // Each property is followed once per level, so the work stays far below this limit however many ways lead to it.
    [Theory]
    [InlineData("var(--v0)", "url(https://example.test/a.png)")]
    [InlineData("var(--v0,url(https://example.test/a.png))", "")]
    public void CustomPropertiesThatReferToEachOtherAreFollowedOnce(string background, string lastValue) {
        const int Count = 40;
        string declarations = string.Concat(Enumerable.Range(0, Count).Select(index => "--v" + index + ":"
            + string.Concat(Enumerable.Range(0, Count).Where(other => other != index).Select(other => "var(--v" + other + ") "))
            + (index == Count - 1 ? lastValue : string.Empty) + ";"));
        string html = "<style>:root{" + declarations + "}p{background:" + background + "}</style><p>Text</p>";

        HtmlResourceManifest manifest = HtmlResourcePipeline.BuildManifest(html, LimitSelectorEvaluations(10_000));

        Assert.Contains(manifest.Resources, resource => resource.Source == "https://example.test/a.png");
    }

    [Theory]
    // Two ways lead to the same property.
    [InlineData("--a:var(--b) var(--c);--b:var(--d);--c:var(--d);--d:url(https://example.test/a.png)")]
    // The long way to --h ends at the depth limit; the short way still reaches the image behind it.
    [InlineData("--a:var(--b) var(--h);--b:var(--c);--c:var(--d);--d:var(--e);--e:var(--f);--f:var(--g);--g:var(--h);--h:var(--i);--i:url(https://example.test/a.png)")]
    public void CustomPropertiesReachedInMoreThanOneWayResolveToTheirImage(string declarations) {
        HtmlResourceManifest manifest = HtmlResourcePipeline.BuildManifest(
            "<style>p{" + declarations + ";background:var(--a)}</style><p>Text</p>");

        Assert.Single(manifest.Resources, resource => resource.Source == "https://example.test/a.png");
    }
}
