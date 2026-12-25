using OfficeIMO.Html;
using Xunit;

namespace OfficeIMO.Tests;

public sealed partial class HtmlRenderingTests {
    private const string FloatedIcon = "<div style='float:left;width:50px;height:20px'></div>";
    private const string TextBox = "<span style='display:inline-block;width:30px;height:10px'></span>";

    /// <summary>A box that shrinks to its content leaves room for its floats beside the text of their line.</summary>
    [Theory]
    [InlineData(FloatedIcon + TextBox, 80D)]
    [InlineData(FloatedIcon + FloatedIcon + TextBox, 130D)]
    [InlineData(TextBox + "<div style='float:right;width:50px;height:20px'></div>", 80D)]
    [InlineData("<div><div>" + FloatedIcon + TextBox + "</div></div>", 80D)]
    [InlineData(FloatedIcon + "<div style='float:left;clear:left;width:70px;height:20px'></div>", 70D)]
    [InlineData(FloatedIcon + "<div style='overflow:hidden'>" + TextBox + "</div>", 80D)]
    [InlineData(FloatedIcon + "<p style='margin:0'>" + TextBox + "</p>", 50D)]
    [InlineData(TextBox + "<br>" + FloatedIcon + TextBox, 80D)]
    public void HtmlFloat_WidensBoxesThatShrinkToTheirContent(string content, double expected) {
        string[] boxes = {
            "<div style='display:flex'><div id='a'>" + content + "</div></div>",
            "<div style='display:grid;grid-template-columns:auto 1fr'><div id='a'>" + content + "</div><div></div></div>",
            "<div id='a' style='display:inline-block'>" + content + "</div>",
            "<div id='a' style='float:left'>" + content + "</div>",
            "<table style='border-spacing:0'><tr><td id='a' style='padding:0'>" + content + "</td></tr></table>"
        };
        foreach (string box in boxes) {
            HtmlRenderDocument rendered = RenderFlex("<!DOCTYPE html><style>body{margin:0}#a{background:#eee}</style>" + box, 400D);
            Assert.Equal(expected, FindFlexShape(rendered, (box.StartsWith("<table", StringComparison.Ordinal) ? "td" : "div") + "#a").Width, 1);
        }
    }

    [Fact]
    public void HtmlFloat_SetsTheSmallestWidthButNeverJoinsTheWordBesideIt() {
        HtmlRenderDocument rendered = RenderFlex("<!DOCTYPE html><style>body{margin:0}#a{background:#eee}</style>"
            + "<div style='display:grid;grid-template-columns:min-content 1fr'><div id='a'>" + FloatedIcon + TextBox + "</div><div></div></div>", 400D);
        Assert.Equal(50D, FindFlexShape(rendered, "div#a").Width, 1);
    }

    [Fact]
    public void HtmlFloat_LeavesTheStyledFirstLetterAfterItInTheWidthOfTheBox() {
        double Width(string rules, string letter) => FindFlexShape(RenderFlex("<!DOCTYPE html><style>body,p{margin:0}#a{float:left;background:#eee}" + rules
            + "</style><p id='a'><span style='float:left;width:50px;height:20px'></span>" + letter + "</p>", 400D), "p#a").Width;
        Assert.Equal(Width("", "<b style='font:32px Arial'>A</b>lpha"), Width("p::first-letter{font:32px Arial}", "Alpha"), 1);
    }
}
