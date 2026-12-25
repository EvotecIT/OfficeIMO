using OfficeIMO.Html;
using System;
using System.Linq;
using Xunit;

namespace OfficeIMO.Tests;

public partial class HtmlRenderingTests {
    // Every paragraph is one 10px line with 7px margins, so "end" stands 17px below "start" when nothing is between them.
    [Theory]
    [InlineData("<p></p>", 17)]
    [InlineData("<p> </p><p><b></b></p>", 17)]
    [InlineData("<header></header><form></form><ul></ul>", 17)]
    [InlineData("<ul style='list-style:none'><li></li></ul>", 17)]
    [InlineData("<p style='margin:20px 0'></p>", 30)]
    [InlineData("<p><br></p>", 34)]
    [InlineData("<p>&nbsp;</p>", 34)]
    [InlineData("<p style='min-height:5px'></p>", 29)]
    [InlineData("<p style='padding:2px'></p>", 28)]
    [InlineData("<p style='font-size:0'>hidden</p>", 34)]
    [InlineData("<p style='font-size:0'><a href='#x'><b>hidden</b></a></p>", 34)]
    [InlineData("<p style='font-size:0'>&nbsp;</p>", 34)]
    [InlineData("<p style='font-size:0;white-space:pre-wrap'> </p>", 34)]
    [InlineData("<style>i::before{content:'x';font-size:0;vertical-align:top}</style><p><i></i></p>", 34)]
    [InlineData("<p><span style='font-size:0;vertical-align:top'>hidden</span></p>", 34)]
    [InlineData("<p style='font-size:0'> <span style='display:none'>x</span><span style='position:absolute'>x</span> </p>", 17)]
    [InlineData("<div style='font-size:0;margin:0'> <div style='font-size:10px'>a</div> <div style='font-size:10px'>b</div> </div>", 44)]
    [InlineData("<div style='font-size:0;margin:0'> <div style='display:inline-block;vertical-align:top;font-size:10px;width:50%'>a</div> <div style='display:inline-block;vertical-align:top;font-size:10px;width:50%'>b</div> </div>", 34)]
    [InlineData("<div style='margin:5px 0'><p></p><p></p></div>", 17)]
    [InlineData("<div style='margin:0'><p style='margin:12px 0 25px'></p></div>", 35)]
    public void HtmlBlocks_WithoutALineTakeNoHeight(string between, int distance) =>
        Assert.Equal(distance, EmptyBlockDistance(between + "<p>end</p>"));

    [Theory]
    [InlineData("<section><header></header><p>end</p></section>", 17)]
    [InlineData("<section><p style='margin:3px 0 20px'></p><p>end</p></section>", 30)]
    [InlineData("<section style='border-top:1px solid'><p style='margin:3px 0 20px'></p><p>end</p></section>", 38)]
    [InlineData("<section><p>x</p><p style='margin:20px 0 3px'></p></section><p>end</p>", 47)]
    [InlineData("<section style='border-bottom:1px solid'><p>x</p><p style='margin:20px 0 3px'></p></section><p>end</p>", 55)]
    public void HtmlBlocks_EmptyOnesAtTheEdgeOfABoxJoinItsMargin(string content, int distance) =>
        Assert.Equal(distance, EmptyBlockDistance(content));

    [Theory]
    [InlineData("<section><p>x</p><div style='position:relative;margin:0 0 20px'><b>end</b></div></section>", 34)]
    [InlineData("<section><p>x</p><div style='position:relative;margin:12px 0 20px'><b>end</b></div></section>", 39)]
    [InlineData("<section><div style='position:relative;margin:12px 0 20px'><b>end</b></div><p>x</p></section>", 30)]
    [InlineData("<section style='border-top:1px solid'><div></div><div style='position:relative;margin:12px 0'><b>end</b></div></section>", 30)]
    public void HtmlBlocks_EmptyOnesKeepTheirPositionedContentInPlace(string content, int distance) =>
        Assert.Equal(distance, EmptyBlockDistance("<style>b{position:absolute;top:0;left:0;font-weight:400}</style>" + content));

    private static double EmptyBlockDistance(string content) {
        HtmlRenderDocument rendered = HtmlRenderTestDriver.Render(
            "<!DOCTYPE html><style>@page{size:300px 400px;margin:0}body{margin:0;font:10px/10px Arial}p{margin:7px 0}ul{margin:7px 0;padding:0}</style><p>start</p>" + content,
            new HtmlRenderOptions { Mode = HtmlRenderMode.Paged });
        HtmlRenderText[] texts = EnumerateRenderVisuals(Assert.Single(rendered.Pages).Scene).OfType<HtmlRenderText>().ToArray();
        return Math.Round(texts.Single(text => text.Text == "end").Y - texts.Single(text => text.Text == "start").Y, 3);
    }
}
