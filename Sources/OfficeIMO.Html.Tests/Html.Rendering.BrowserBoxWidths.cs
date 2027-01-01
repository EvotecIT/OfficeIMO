using OfficeIMO.Html;
using Xunit;

namespace OfficeIMO.Tests;

/// <summary>Column widths, right-to-left placement and stretched boxes. The expected numbers are those that Chromium gives.</summary>
public sealed partial class HtmlRenderingTests {
    private const string Words = "<i></i> <i></i> <i></i>"; // 60 to 180 pixels

    [Theory]
    [InlineData("", "<td width=70>" + Words + "<td>" + Words, 70D, 180D)]
    [InlineData("width:300px", "<td width=70>" + Words + "<td>" + Words, 70D, 230D)]
    [InlineData("width:300px", "<td width=10>" + Words + "<td>" + Words, 60D, 240D)]
    [InlineData("width:300px", "<td width=0px>" + Words + "<td>" + Words, 150D, 150D)]
    [InlineData("width:300px", "<td width='0.0%'>" + Words + "<td>" + Words, 150D, 150D)]
    [InlineData("width:300px", "<td width='0.5%'><td>" + Words, 1.5D, 298.5D)]
    [InlineData("width:300px", "<td width=120><i></i><td width=80><i></i>", 180D, 120D)]
    [InlineData("width:300px", "<td width='25%'>" + Words + "<td>" + Words, 75D, 225D)]
    [InlineData("", "<td width='50%'><i></i><td>" + Words, 150D, 150D)]
    [InlineData("width:300px", "<td width=70>" + Words + "<td>" + Words + "<tr><td>" + Words + "<td>", 70D, 230D)]
    public void HtmlTableColumns_FollowCellWidthsAsInBrowsers(string table, string cells, double first, double second) {
        HtmlRenderDocument rendered = RenderBoxWidths("<table style='" + table + "'><tr>" + cells.Replace("<tr>", "<tr class=next>") + "</table>");

        HtmlRenderShape[] painted = rendered.Pages[0].Visuals.OfType<HtmlRenderShape>().Where(shape => shape.Source == "td").Take(2).ToArray();
        Assert.Equal(new[] { first, second }, painted.Select(shape => Math.Round(shape.Width, 3)));
    }

    [Theory]
    [InlineData("<div id=b style='width:100px'></div>", 200D)]
    [InlineData("<div id=b style='width:100px;margin:0 20px 0 50px'></div>", 180D)]
    [InlineData("<div id=b style='width:340px'></div>", -40D)]
    [InlineData("<div id=b style='width:100px;margin:0 auto'></div>", 100D)]
    [InlineData("<div dir=ltr><div id=b style='width:100px'></div></div>", 0D)]
    [InlineData("<div id=b style='width:fit-content'>" + Words + "</div>", 120D)]
    [InlineData("<table id=b><tr><td><i></i></table>", 240D)]
    [InlineData("<div id=b style='display:flex;max-width:90px'></div>", 210D)]
    [InlineData("<div style='display:grid;grid-template-columns:80px 120px'><p></p><div id=b></div></div>", 100D)]
    [InlineData("<div style='display:grid;grid-template-columns:80px 120px'><div id=b style='justify-self:end;width:30px'></div></div>", 220D)]
    [InlineData("<input id=b style='display:block;width:100px'>", 186D)]
    [InlineData("<input id=b style='display:block;width:stretch'>", 0D)]
    [InlineData("<div style='display:grid;grid-template-columns:60px 140px;gap:10px'><div dir=ltr style='display:grid;grid-column:span 2;grid-template-columns:subgrid'><p></p><div id=b></div></div></div>", 240D)]
    [InlineData("<div style='display:grid;grid-template-columns:[x] 60px [y] 140px;gap:10px'><div dir=ltr style='display:grid;grid-column:span 2;grid-template-columns:subgrid'><div id=b style='grid-column:y/x'></div></div></div>", 240D)]
    [InlineData("<div style='display:grid;grid-template-columns:60px 140px;gap:10px'><div style='display:grid;grid-column:span 2;grid-template-columns:subgrid;padding-right:20px'><div id=b></div></div></div>", 240D)]
    [InlineData("<div style='display:grid;justify-content:start;grid-template-columns:auto auto'><p style='width:130px'></p><div dir=ltr style='display:grid;grid-row:2;grid-column:span 2;grid-template-columns:subgrid;padding-left:20px'><i></i><div id=b></div><i></i><p style='width:110px'></p></div></div>", 170D)]
    [InlineData("<div style='position:relative'><div id=b style='position:absolute;width:30px'></div></div>", 270D)]
    public void HtmlRightToLeftBlock_PlacesNarrowBoxesAtItsRightEdge(string content, double x) {
        HtmlRenderDocument rendered = RenderBoxWidths("<div dir=rtl>" + content + "</div>");

        Assert.Equal(x, Assert.Single(rendered.Pages[0].Visuals.OfType<HtmlRenderShape>(), IsNamedBox).X, 3);
    }

    [Theory]
    [InlineData("<div id=b style='float:left;width:stretch;margin:0 10px;padding:0 5px'></div>", 280D, 20D)]
    [InlineData("<div id=b style='float:left;width:-webkit-fill-available'></div>", 300D, 20D)]
    [InlineData("<div id=b style='width:400px;max-width:stretch'></div>", 300D, 20D)]
    [InlineData("<div style='height:90px;border:1px solid;width:298px'><div id=b style='height:stretch;margin:5px 0'></div></div>", 298D, 80D)]
    [InlineData("<div id=b style='height:stretch'></div>", 300D, 20D)]
    [InlineData("<div style='position:relative;height:90px'><div id=b style='position:absolute;left:20px;top:30px;width:stretch;height:stretch'></div></div>", 280D, 60D)]
    [InlineData("<div style='position:relative;height:90px'><div id=b style='position:absolute;left:20px;top:30px;width:400px;max-width:stretch;min-height:stretch'></div></div>", 280D, 60D)]
    [InlineData("<div style='position:relative;height:90px'><div id=b style='position:absolute;left:20px;top:50px;width:50%;height:200px;max-height:stretch'></div></div>", 150D, 40D)]
    [InlineData("<div style='container-type:inline-size;position:relative;width:200px;height:90px'><div style='container-type:inline-size;width:50px'><p></p></div><div id=b style='position:absolute;width:400px;max-width:calc(100% - 10cqw)'></div></div>", 180D, 20D)]
    [InlineData("<div style='display:flex;flex-direction:column;height:90px'><div id=b style='flex:none;flex-basis:stretch'></div></div>", 300D, 90D)]
    [InlineData("<div style='display:flex;flex-direction:column'><div style='flex-basis:stretch;height:0'></div><div id=b></div></div>", 300D, 20D)]
    [InlineData("<div style='float:left'><div id=b style='width:stretch'></div><p style='width:70px'></p></div>", 70D, 20D)]
    [InlineData("<div style='display:flex'><div id=b style='flex:none;flex-basis:min-content;width:200px'>" + Words + "</div></div>", 60D, 60D)]
    [InlineData("<div style='display:flex'><div id=b style='flex:none;flex-basis:min-content;width:min-content'>" + Words + "</div></div>", 60D, 60D)]
    [InlineData("<div style='display:flex;width:500px'><div id=b style='flex:1 0 min-content;min-width:100px'>" + Words + "</div><div style='flex:1 0 0px'></div></div>", 280D, 20D)]
    [InlineData("<div style='display:flex;width:200px'><div id=b style='flex:0 1 max-content;min-width:0;max-width:120px'>" + Words + "</div><div style='flex:0 1 180px;min-width:0'></div></div>", 100D, 60D)]
    [InlineData("<div style='display:flex'><div id=b style='flex:none;flex-basis:content;width:20px'>" + Words + "</div></div>", 180D, 20D)]
    [InlineData("<div style='display:flex'><input id=b style='box-sizing:content-box;flex:1 1 0px;min-width:0;width:stretch;height:40px'></div>", 300D, 50D)]
    [InlineData("<div style='display:flex'><input id=b style='box-sizing:content-box;flex:none;width:stretch;height:40px'></div>", 300D, 50D)]
    [InlineData("<div style='display:flex;flex-direction:column;height:90px'><textarea id=b style='flex:1 1 0px;min-height:0'></textarea></div>", 300D, 90D)]
    [InlineData("<div style='display:flex;flex-direction:column;height:90px'><textarea id=b style='flex:1 1 0px;min-height:0;height:stretch;width:stretch'></textarea></div>", 300D, 90D)]
    [InlineData("<div style='display:flex;flex-direction:column;height:120px'><textarea id=b style='flex:0 0 80px;min-height:0'></textarea></div>", 300D, 90D)]
    [InlineData("<div style='display:flex'><textarea id=b style='box-sizing:content-box;flex:1 1 0px;min-width:stretch;height:40px'></textarea></div>", 300D, 50D)]
    [InlineData("<div style='display:flex;flex-direction:column;height:120px'><textarea id=b style='flex:1;max-height:60px'></textarea></div>", 300D, 70D)]
    [InlineData("<div style='display:flex'><textarea id=b style='flex:0 0 100px;min-width:0'></textarea><div style='height:90px;width:20px'></div></div>", 114D, 90D)]
    public void HtmlBoxSize_StretchesOrFollowsItsContent(string content, double width, double height) {
        HtmlRenderDocument rendered = RenderBoxWidths(content);

        HtmlRenderShape box = Assert.Single(rendered.Pages[0].Visuals.OfType<HtmlRenderShape>(), IsNamedBox);
        Assert.Equal((width, height), (Math.Round(box.Width, 3), Math.Round(box.Height, 3)));
        rendered.ThrowIfLoss();
    }

    [Theory]
    [InlineData("display:block;width:min-content")]
    [InlineData("display:inline-block;width:min-content")]
    [InlineData("display:inline-block;position:absolute;width:min-content")]
    [InlineData("display:block;position:absolute;left:262px;width:stretch")]
    [InlineData("flex:none;flex-basis:min-content}#g{display:flex")]
    public void HtmlGeneratedBox_TakesTheWidthOfItsContent(string declarations) {
        HtmlRenderDocument rendered = RenderBoxWidths("<style>#g{position:relative}#g::before{content:'one two three';background:lime;" + declarations + "}</style><div id=g></div>");

        Assert.Equal(3, rendered.Pages[0].Visuals.OfType<HtmlRenderText>().Select(text => text.Y).Distinct().Count());
        Assert.DoesNotContain(rendered.Diagnostics, item => item.Code == HtmlRenderDiagnosticCodes.IntrinsicSizeUnsupported);
    }

    private static bool IsNamedBox(HtmlRenderShape shape) => shape.Source?.EndsWith("#b", StringComparison.Ordinal) == true && shape.Shape.FillColor.HasValue;

    private static HtmlRenderDocument RenderBoxWidths(string content) => RenderFlex("<!DOCTYPE html><style>"
        + "body{margin:0;font-size:16px;line-height:1}i{display:inline-block;width:60px;height:20px;vertical-align:top}p{margin:0;height:1px}"
        + "table{border-spacing:0}td{padding:0;background:#eee;font-size:0}#b{background:lime;min-height:20px;font-size:0}</style>" + content, 300D);
}
