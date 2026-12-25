using OfficeIMO.Html;
using Xunit;

namespace OfficeIMO.Tests;

public sealed partial class HtmlRenderingTests {
    private const string FlexPair = "<div id='a' style='width:50px;height:20px'></div><div id='b' style='width:50px;height:40px'></div>";

    /// <summary>Positions come from CSS Flexible Box Layout, for a container 300 pixels wide.</summary>
    [Theory]
    // The extra height of min-height is shared out like the one of height.
    [InlineData("min-height:100px;align-items:center", FlexPair, "a:0,40 b:50,30")]
    [InlineData("min-height:100px;align-items:flex-end", FlexPair, "a:0,80 b:50,60")]
    [InlineData("min-height:30px;align-items:center", FlexPair, "a:0,10 b:50,0")]
    [InlineData("height:200px;max-height:100px;align-items:center", FlexPair, "a:0,40 b:50,30")]
    [InlineData("min-height:100px;box-sizing:border-box;padding:10px 0;align-items:center", FlexPair, "a:0,40 b:50,30")]
    [InlineData("flex-direction:column;min-height:100px;justify-content:center", FlexPair, "a:0,20 b:0,40")]
    // Lines share it too, also when a wrapping row needs only one.
    [InlineData("flex-wrap:wrap;min-height:100px;align-content:center", FlexPair, "a:0,30 b:50,30")]
    [InlineData("width:60px;flex-wrap:wrap;min-height:100px;align-content:space-between", FlexPair, "a:0,0 b:0,60")]
    [InlineData("width:60px;flex-wrap:wrap;min-height:100px", FlexPair, "a:0,0 b:0,40")]
    // A nested box is centred in the height it gets from its row.
    [InlineData("min-height:100px", "<div style='display:flex;align-items:center'>" + FlexPair + "</div>", "a:0,40 b:50,30")]
    [InlineData("min-height:100px;align-items:center", "<div style='display:flex;align-items:center;min-height:60px'>" + FlexPair + "</div>", "a:0,40 b:50,30")]
    // Right-to-left rows start at the right edge.
    [InlineData("direction:rtl", FlexPair, "a:250,0 b:200,0")]
    [InlineData("direction:rtl;flex-direction:row-reverse", FlexPair, "a:0,0 b:50,0")]
    [InlineData("direction:rtl;gap:10px;justify-content:flex-end", FlexPair, "a:60,0 b:0,0")]
    [InlineData("direction:rtl;flex-direction:row-reverse;justify-content:start", FlexPair, "a:200,0 b:250,0")]
    [InlineData("direction:rtl;justify-content:end", FlexPair, "a:50,0 b:0,0")]
    [InlineData("direction:rtl;justify-content:left", FlexPair, "a:50,0 b:0,0")]
    [InlineData("direction:rtl;justify-content:space-between", FlexPair, "a:250,0 b:0,0")]
    [InlineData("direction:rtl", "<div id='a' style='width:50px;height:20px'></div><div id='b' style='width:50px;height:20px;margin-right:auto'></div>", "a:250,0 b:0,0")]
    [InlineData("direction:rtl;width:60px;flex-wrap:wrap", FlexPair, "a:10,0 b:10,20")]
    // So do the items and the wrapped columns of a column container.
    [InlineData("direction:rtl;flex-direction:column", FlexPair, "a:250,0 b:250,20")]
    [InlineData("direction:rtl;flex-direction:column;align-items:flex-end", FlexPair, "a:0,0 b:0,20")]
    [InlineData("direction:rtl;flex-direction:column;flex-wrap:wrap;height:40px;align-content:flex-start", FlexPair, "a:250,0 b:200,0")]
    // An absolutely positioned child stands where it would as the only item.
    [InlineData("direction:rtl;position:relative;height:40px", "<div id='a' style='position:absolute;width:50px;height:20px'></div>", "a:250,0")]
    public void HtmlFlex_ItemsStandWhereBrowsersPlaceThem(string container, string items, string expected) {
        HtmlRenderDocument rendered = RenderFlex("<!DOCTYPE html><style>body{margin:0;width:300px}[id]{background:#eee}</style><div style='display:flex;"
            + container + "'>" + items + "</div>", 400D);

        foreach (string item in expected.Split(' ')) {
            string[] parts = item.Split(':', ',');
            HtmlRenderShape shape = FindFlexShape(rendered, "div#" + parts[0]);
            Assert.Equal(item, parts[0] + ":" + Math.Round(shape.X) + "," + Math.Round(shape.Y));
        }
    }
}
