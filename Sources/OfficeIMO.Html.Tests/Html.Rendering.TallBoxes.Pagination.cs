using OfficeIMO.Html;
using Xunit;

namespace OfficeIMO.Tests;

public sealed partial class HtmlRenderingTests {
    /// <summary>A box that is taller than its content fills the page before it continues on the next one.</summary>
    [Theory]
    [InlineData("min-height:200px")]
    [InlineData("height:200px")]
    [InlineData("min-height:180px;padding:10px 0")]
    [InlineData("display:flex;min-height:200px")]
    [InlineData("display:flex;height:200px;align-items:flex-start")]
    [InlineData("display:flex;flex-direction:column;min-height:200px")]
    [InlineData("display:grid;min-height:200px")]
    [InlineData("height:500px")]
    public void HtmlTallBox_EmptyHeightContinuesOnTheNextPage(string style) {
        double height = style == "height:500px" ? 500D : 200D;
        HtmlRenderDocument rendered = HtmlRenderTestDriver.Render(HtmlConversionDocument.Parse(
            "<!DOCTYPE html><style>body{margin:0;font:10px/10px Arial}p{margin:0}</style><div style='height:100px'></div>"
            + "<div style='" + style + "'><p>inside</p></div><p>after</p>"), new HtmlRenderOptions {
                Mode = HtmlRenderMode.Paged,
                PageSize = new OfficePageSize(global::OfficeIMO.OfficeLength.Inches(300D / HtmlRenderOptions.CssPixelsPerInch), global::OfficeIMO.OfficeLength.Inches(220D / HtmlRenderOptions.CssPixelsPerInch)),
                HonorCssPageRules = false,
                Margins = HtmlRenderMargins.All(0D)
            });

        (int Page, double Y) Find(string text) => rendered.Pages.SelectMany((page, index) => page.Visuals.OfType<HtmlRenderText>()
            .Where(visual => visual.Text == text).Select(visual => (index, visual.Y))).Single();
        Assert.Equal(0, Find("inside").Page);
        (int page, double y) = Find("after");
        Assert.Equal(100D + height, page * 220D + y, 0);
    }
}
