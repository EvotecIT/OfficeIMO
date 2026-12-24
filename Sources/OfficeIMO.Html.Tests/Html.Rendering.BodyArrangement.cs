using OfficeIMO.Html;
using Xunit;

namespace OfficeIMO.Tests;

public sealed partial class HtmlRenderingTests {
    /// <summary>A grid or flex row on body arranges its children on every page, inside its own margin and padding.</summary>
    [Theory]
    [InlineData("display:grid;grid-template-columns:100px 1fr", 0D, 100D)]
    [InlineData("display:grid;grid-template-columns:100px 1fr;margin:10px;padding:5px", 15D, 115D)]
    [InlineData("display:flex", 0D, 100D)]
    [InlineData("display:flex;flex-direction:row-reverse;width:300px", 200D, 0D)]
    public void HtmlPagedBody_ArrangesItsChildrenBesideEachOther(string style, double asideX, double mainX) {
        HtmlRenderDocument rendered = RenderArrangedBody(style,
            "<aside style='width:100px'><p>Side</p></aside><main style='width:200px'>"
            + string.Concat(Enumerable.Range(1, 12).Select(line => "<p>Line" + line + "</p>")) + "</main>");

        Assert.Equal(2, rendered.Pages.Count);
        Assert.Equal(asideX, FindBodyText(rendered, 0, "Side").X, 1);
        Assert.Equal(mainX, FindBodyText(rendered, 0, "Line1").X, 1);
        Assert.Equal(FindBodyText(rendered, 0, "Side").Y, FindBodyText(rendered, 0, "Line1").Y, 1);
        Assert.Equal(mainX, FindBodyText(rendered, 1, "Line12").X, 1);
    }

    [Fact]
    public void HtmlPagedBody_GridKeepsThePageBreaksBetweenItsSections() {
        HtmlRenderDocument rendered = RenderArrangedBody("display:grid",
            "<section><p>One</p></section><section style='break-before:page'><p>Two</p></section>");

        Assert.Equal(2, rendered.Pages.Count);
        FindBodyText(rendered, 1, "Two");
    }

    private static HtmlRenderDocument RenderArrangedBody(string style, string content) =>
        HtmlRenderTestDriver.Render(HtmlConversionDocument.Parse("<!DOCTYPE html><style>@page{size:400px 200px;margin:0}"
            + "body{margin:0;" + style + "}p{margin:0;height:20px;line-height:20px}</style>" + content), new HtmlRenderOptions {
            Mode = HtmlRenderMode.Paged,
            HonorCssPageRules = true,
            Margins = HtmlRenderMargins.All(0D)
        });

    private static HtmlRenderText FindBodyText(HtmlRenderDocument rendered, int page, string text) =>
        Assert.Single(rendered.Pages[page].Visuals.OfType<HtmlRenderText>(), visual => visual.Text == text);
}
