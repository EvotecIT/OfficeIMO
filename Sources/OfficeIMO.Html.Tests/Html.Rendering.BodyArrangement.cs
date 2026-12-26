using OfficeIMO.Drawing;
using OfficeIMO.Html;
using Xunit;

namespace OfficeIMO.Tests;

public sealed partial class HtmlRenderingTests {
    /// <summary>A grid or flex row on body arranges its children on every page, inside its own margin and padding.</summary>
    [Theory]
    [InlineData("display:grid;grid-template-columns:100px 1fr", 0D, 100D)]
    [InlineData("display:grid;grid-template-columns:100px 1fr;margin:10px;padding:5px", 15D, 115D)]
    [InlineData("display:grid;grid-template-columns:100px 1fr}body::before{content:none;break-before:page", 0D, 100D)]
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

    /// <summary>Content that needs separate blocks keeps them: forced breaks, headings, page sizes and generated images.</summary>
    [Theory]
    [InlineData("", "<p>One</p><section style='break-before:page'><p>Two</p></section>")]
    [InlineData("div::before{content:'x';display:block;break-before:page}", "<p>One</p><div><p>Two</p></div>")]
    [InlineData("", "<div style='height:170px'>One</div><h2 style='break-after:avoid;margin:0;font-size:14px;line-height:20px'>Two</h2><p>Three</p>")]
    [InlineData("", "<div style='display:contents'><div style='height:170px'>One</div><h2 style='break-after:avoid;margin:0;font-size:14px;line-height:20px'>Two</h2><p>Three</p></div>")]
    [InlineData("div{height:100vh}@page:first{size:400px 100px}", "<div>One</div><div>Two</div>")]
    public void HtmlPagedBody_GridKeepsWhatNeedsSeparateBlocks(string rules, string content) {
        HtmlRenderDocument rendered = RenderArrangedBody("display:grid", "<style>" + rules + "</style>" + content);

        Assert.Equal(2, rendered.Pages.Count);
        Assert.Equal(0D, FindBodyText(rendered, 0, "One").Y, 0);
        FindBodyText(rendered, 1, "Two");
    }

    [Theory]
    [InlineData("display:grid")]
    [InlineData("display:flex")]
    public void HtmlPagedBody_KeepsRepeatingTheHeaderOfATableOnEveryPage(string style) {
        HtmlRenderDocument rendered = RenderArrangedBody(style, "<table><thead><tr><th>Header</th></tr></thead><tbody>"
            + string.Concat(Enumerable.Repeat("<tr><td>Row</td></tr>", 20)) + "</tbody></table>");
        Assert.True(rendered.Pages.Count > 1);
        for (int page = 0; page < rendered.Pages.Count; page++) FindBodyText(rendered, page, "Header");
    }

    /// <summary>A forced page break in the main column keeps the sidebar beside it, unless the sidebar continues past the break.</summary>
    [Theory]
    [InlineData("display:grid;grid-template-columns:100px 1fr", 1, 100D)]
    [InlineData("display:flex", 1, 100D)]
    [InlineData("display:grid;grid-template-columns:100px 1fr", 6, 0D)]
    [InlineData("display:flex", 6, 0D)]
    public void HtmlPagedBody_KeepsAForcedBreakInOneColumn(string style, int sideLines, double mainX) {
        HtmlRenderDocument rendered = RenderArrangedBody(style, "<aside style='width:100px'>"
            + string.Concat(Enumerable.Repeat("<p>Side</p>", sideLines))
            + "</aside><main><p>One</p><p style='break-before:page'>Two</p></main>");

        Assert.Equal(2, rendered.Pages.Count);
        Assert.Equal(mainX, FindBodyText(rendered, 0, "One").X, 1);
        Assert.Equal(0D, FindBodyText(rendered, 1, "Two").Y, 0);
    }

    /// <summary>Children are stacked where a grid would lose a repeated header, with nothing left over from the grid.</summary>
    [Theory]
    [InlineData("")]
    [InlineData(";padding:10px")]
    [InlineData(";margin:5px auto;max-width:350px")]
    public void HtmlPagedBody_StacksAGridThatCannotRepeatItsTableHeader(string box) {
        HtmlRenderDocument rendered = RenderArrangedBody("display:grid;grid-template-columns:100px 1fr" + box,
            "<p>Top</p><div style='position:absolute'>Loose</div><p>Next</p><p>Side</p><div style='display:table'>"
            + "<div style='display:table-header-group'><div style='display:table-row'><div style='display:table-cell'>Header</div></div></div>"
            + string.Concat(Enumerable.Repeat("<div style='display:table-row'><div style='display:table-cell'>Row</div></div>", 20)) + "</div>");

        Assert.Equal(20D, FindBodyText(rendered, 0, "Loose").Y - FindBodyText(rendered, 0, "Top").Y, 0);
        Assert.True(rendered.Pages.Count > 1);
        for (int page = 0; page < rendered.Pages.Count; page++) FindBodyText(rendered, page, "Header");
    }

    /// <summary>Only a loss that stacking repairs stacks the body: a table beside a sidebar on pages with different margins does, a nested grid does not.</summary>
    [Theory]
    [InlineData("@page:left{margin-top:20px}", "", 0D, true)]
    [InlineData("", "display:grid;grid-template-columns:50px 1fr", 150D, false)]
    public void HtmlPagedBody_StacksOnlyForALossThatThisRepairs(string rules, string main, double tableX, bool repeats) {
        HtmlRenderDocument rendered = RenderArrangedBody("display:grid;grid-template-columns:100px 1fr", "<style>" + rules + "</style>"
            + "<aside><p>Side</p></aside><main style='" + main + "'>" + (main.Length > 0 ? "<p>A</p><p>B</p><p>C</p>" : "")
            + "<table style='border-spacing:0'><thead><tr><th style='padding:0;text-align:left'>Header</th></tr></thead><tbody>"
            + string.Concat(Enumerable.Repeat("<tr><td>Row</td></tr>", 20)) + "</tbody></table></main>");

        Assert.Equal(tableX, FindBodyText(rendered, 0, "Header").X, 1);
        Assert.Equal(repeats, rendered.Pages[1].Visuals.OfType<HtmlRenderText>().Any(text => text.Text == "Header"));
    }

    [Theory]
    [InlineData("body")]
    [InlineData("section")]
    public void HtmlPagedBody_GridKeepsAnImageGeneratedBeforeItsContent(string owner) {
        string image = Convert.ToBase64String(OfficePngWriter.Encode(new OfficeRasterImage(20, 10, OfficeColor.Red)));
        HtmlRenderDocument rendered = RenderArrangedBody("display:grid",
            "<style>section{display:contents}" + owner + "::before{content:url(data:image/png;base64," + image + ")}</style><section><p>One</p></section>");
        Assert.Single(rendered.Pages[0].Visuals.OfType<HtmlRenderImage>());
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
