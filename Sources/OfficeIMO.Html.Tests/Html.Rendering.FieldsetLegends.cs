using OfficeIMO.Drawing;
using OfficeIMO.Html;
using Xunit;

namespace OfficeIMO.Tests;

public sealed partial class HtmlRenderingTests {
    // The frame is 2px wide, the padding 5.6px above, 12px beside and 10px below. Every line is 20px high.
    [Theory]
    [InlineData("", "", 16D, 0D, 25.6D, 57.6D)]
    [InlineData("border:30px solid", "", 44D, 5D, 35.6D, 95.6D)]
    [InlineData("", "margin:5px 0 15px 30px", 46D, 0D, 40.6D, 72.6D)]
    [InlineData("", "margin:0 auto", 180D, 0D, 25.6D, 57.6D)]
    [InlineData("height:60px", "", 16D, 0D, 25.6D, 79.6D)]
    [InlineData("box-sizing:border-box;height:80px", "", 16D, 0D, 25.6D, 80D)]
    [InlineData("display:flex", "", 16D, 0D, 25.6D, 57.6D)]
    [InlineData("display:grid", "", 16D, 0D, 25.6D, 57.6D)]
    [InlineData("columns:2", "", 16D, 0D, 25.6D, 57.6D)]
    [InlineData("", "display:inline", 16D, 0D, 25.6D, 57.6D)]
    [InlineData("position:relative", "position:relative;left:10px", 26D, 0D, 25.6D, 57.6D)]
    // These legends are ordinary content, which starts at 7.6px.
    [InlineData("", "float:left", 16D, 7.6D, 7.6D, 39.6D)]
    [InlineData("", "position:absolute", 16D, 7.6D, 7.6D, 39.6D)]
    public void FieldsetLegend_StandsInTheTopBorder(string fieldset, string legend,
        double legendX, double legendY, double contentY, double after) {
        HtmlRenderDocument rendered = RenderFlex("<!DOCTYPE html><body style='margin:0;font:16px/20px Arial'><fieldset style='margin:0;" + fieldset
            + "'><legend style='width:40px;" + legend + "'>Title</legend><div>Body</div></fieldset><div>After</div>", 400D);

        Assert.Equal(legendX, Text("Title").X, 3);
        Assert.Equal(legendY, Text("Title").LayoutY, 3);
        Assert.Equal(contentY, Text("Body").LayoutY, 3);
        Assert.Equal(after, Text("After").LayoutY, 3);

        HtmlRenderText Text(string value) => Assert.Single(EnumerateRenderVisuals(rendered.Pages[0].Scene).OfType<HtmlRenderText>(), item => item.Text.Trim() == value);
    }

    [Fact]
    public void FieldsetLegend_OnlyTheFirstOneLeavesTheContent() {
        HtmlRenderDocument rendered = RenderFlex("<!DOCTYPE html><body style='margin:0;font:16px/20px Arial'>"
            + "<fieldset style='margin:0;position:relative'><p style='margin:0'>First</p><legend>One</legend><legend>Two</legend>"
            + "<i style='position:absolute;top:0'>Placed</i></fieldset>", 400D);
        var tops = EnumerateRenderVisuals(rendered.Pages[0].Scene).OfType<HtmlRenderText>().ToDictionary(text => text.Text.Trim(), text => text.LayoutY);

        Assert.Equal(0D, tops["One"], 3);
        Assert.Equal(25.6D, tops["First"], 3);
        Assert.Equal(45.6D, tops["Two"], 3);
        // The containing block starts below the legend.
        Assert.Equal(20D, tops["Placed"], 3);
    }

    // The page content starts at 100px across and 60px down. The legend is 12px high, so the frame starts 4px lower.
    [Fact]
    public void FieldsetLegend_OpensTheBorderOnlyWhereItStands() {
        HtmlRenderDocument rendered = RenderSideCornerMargins("", "<fieldset style='margin:0;padding:0 10px;border:4px solid red;"
            + "background:yellow;box-decoration-break:clone'><legend style='width:40px;height:12px'></legend>"
            + string.Concat(Enumerable.Repeat("<div style='height:80px'></div>", 5)) + "</fieldset>");
        OfficeRasterImage first = OfficeDrawingRasterRenderer.Render(rendered.Pages[0].CreateDrawing());
        OfficeRasterImage second = OfficeDrawingRasterRenderer.Render(rendered.Pages[1].CreateDrawing());

        Assert.Equal(OfficeColor.White, first.GetPixel(130, 62));
        Assert.Equal(OfficeColor.Yellow, first.GetPixel(130, 66));
        Assert.Equal(OfficeColor.Red, first.GetPixel(108, 66));
        Assert.Equal(OfficeColor.Red, first.GetPixel(250, 66));
        // The next page repeats the frame without the legend.
        Assert.Equal(OfficeColor.Red, second.GetPixel(130, 62));
    }

    // The frame is 4px wide, and the legend 12px high. The content starts below it.
    [Theory]
    [InlineData("display:flex;align-items:flex-start;position:relative", "", "<i style='position:absolute'>Placed</i>", 4D, 12D)]
    [InlineData("position:relative", "", "<div><i style='position:absolute'>Placed</i></div>", 4D, 12D)]
    [InlineData("", "", "<div><i style='position:absolute'>Placed</i></div>", 4D, 12D)]
    [InlineData("position:relative", "<div style='height:12px'></div><div><i style='position:absolute'>Placed</i></div>", "", 4D, 12D, "height:24px")]
    [InlineData("display:flex;width:max-content", "Placed", "", 4D, 0D, "width:200px;height:12px' align='right")]
    [InlineData("display:grid;width:max-content", "Placed", "", 4D, 0D, "width:200px;height:12px' align='right")]
    [InlineData("display:inline-flex", "Placed", "", 4D, 0D, "width:200px;height:12px' align='right")]
    [InlineData("width:max-content;columns:2;column-gap:0", "Placed", "", 4D, 0D, "width:200px;height:12px' align='right")]
    public void FieldsetLegend_DecidesPlacesAndWidths(string fieldset, string title, string content, double x, double y, string legend = "height:12px") {
        HtmlRenderDocument rendered = RenderFlex("<!DOCTYPE html><body style='margin:0;font:10px/12px Arial'><div style='position:relative'><fieldset style='margin:0;padding:0;border:4px solid;"
            + fieldset + "'><legend style='padding:0;" + legend + "'>" + title + "</legend>" + content + "</fieldset></div>", 400D);
        HtmlRenderText placed = Assert.Single(EnumerateRenderVisuals(rendered.Pages[0].Scene).OfType<HtmlRenderText>(), text => text.Text.Trim() == "Placed");

        Assert.Equal(x, placed.X, 3);
        Assert.Equal(y, placed.LayoutY, 3);
    }

    [Fact]
    public void FieldsetLegend_AlignsItsIntrinsicWidth() {
        HtmlRenderDocument rendered = RenderFlex("<!DOCTYPE html><body style='margin:0'><fieldset style='margin:0;padding:0;border:4px solid;width:200px'>"
            + "<legend align='right' style='padding:0;width:min-content'>Wide Wide</legend></fieldset>", 400D);

        HtmlRenderText[] words = EnumerateRenderVisuals(rendered.Pages[0].Scene).OfType<HtmlRenderText>().Where(word => word.Text.Trim().Length > 0).ToArray();
        Assert.Equal(new[] { "Wide", "Wide" }, words.Select(word => word.Text.Trim()));
        Assert.All(words, word => Assert.Equal(204D, word.X + word.Width, 3));
    }

    // The legend is 30px high and 40px wide. The frame starts 13px lower and curves down behind it.
    [Fact]
    public void FieldsetLegend_OpensRoundedCornersBehindIt() {
        HtmlRenderDocument rendered = RenderFlex("<!DOCTYPE html><body style='margin:0'><fieldset style='margin:0;padding:0;border:4px solid red;border-radius:40px;height:100px;width:200px;box-sizing:border-box'>"
            + "<legend style='padding:0;width:40px;height:30px'></legend></fieldset>", 400D);
        OfficeRasterImage image = OfficeDrawingRasterRenderer.Render(rendered.Pages[0].CreateDrawing());

        for (int y = 0; y < 30; y++) for (int x = 5; x < 43; x++) Assert.Equal(OfficeColor.White, image.GetPixel(x, y));
        Assert.Equal(OfficeColor.Red, image.GetPixel(100, 15));
        Assert.Equal(OfficeColor.Red, image.GetPixel(2, 60));
    }

    [Fact]
    public void FieldsetLegend_SetsRunningStrings() {
        HtmlRenderDocument rendered = RenderSideCornerMargins("@top-center{content:string(section)}",
            "<fieldset><legend style=\"string-set:section 'Details'\">Title</legend>Body</fieldset>");

        Assert.Contains(EnumerateRenderVisuals(rendered.Pages[0].Scene).OfType<HtmlRenderText>(), text => text.Text == "Details");
    }

    // The page content starts at 60px down and the frame 4px lower. Its border is 4px wide.
    [Fact]
    public void FieldsetLegend_LeavesTheContentBackgroundInTheFrame() {
        HtmlRenderDocument rendered = RenderSideCornerMargins("", "<fieldset style='margin:0;padding:0;border:4px solid red;"
            + "background:yellow;background-clip:content-box;box-decoration-break:clone'><legend style='width:40px;height:12px'></legend>"
            + string.Concat(Enumerable.Repeat("<div style='height:80px'></div>", 5)) + "</fieldset>");

        Assert.Equal(OfficeColor.Yellow, OfficeDrawingRasterRenderer.Render(rendered.Pages[0].CreateDrawing()).GetPixel(250, 70));
        Assert.Equal(OfficeColor.Yellow, OfficeDrawingRasterRenderer.Render(rendered.Pages[1].CreateDrawing()).GetPixel(250, 66));
    }
}
