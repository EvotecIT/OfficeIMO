using OfficeIMO.Html;
using Xunit;

namespace OfficeIMO.Tests;

public sealed class HtmlTrailingEmptyPageTests {
    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public void PrintKeepsAnExplicitFinalEmptyBlockOnlyWhenItStartsANewPage(bool emptyBlock) {
        string rules = emptyBlock ? "div+div{break-before:page}" : "body,div{break-before:page;break-after:page}";
        string html = "<!doctype html><style>@page{size:200px;margin:10px}body{margin:0}" + rules +
            "</style><div>A</div><div>B</div>" + (emptyBlock ? "<div> </div>" : "");
        var rendered = Print(html);
        Assert.Equal(emptyBlock ? new[] { "A", "B", "" } : new[] { "A", "B" },
            rendered.Pages.Select(page => string.Concat(page.Visuals.OfType<HtmlRenderText>().Select(run => run.Text)).Trim()));
    }

    [Fact]
    public void FinalEmptyBlockUsesItsNamedPageGeometry() {
        var rendered = Print("<!doctype html><style>@page{size:200px;margin:10px}@page other{size:300px}" +
            "body{margin:0}div+div{page:other;break-before:page}</style><div>A</div><div></div>");
        Assert.Equal(new[] { 200D, 300D }, rendered.Pages.Select(page => page.Width));
    }

    private static HtmlRenderDocument Print(string html) {
        var options = new HtmlRenderOptions();
        options.UseBrowserUserAgentStyles();
        return HtmlRenderEngine.Execute(HtmlConversionDocument.Parse(html),
            HtmlRenderRequest.Create(HtmlRenderIntentProfile.PrintPaged, HtmlRenderEncoder.DisplayList, options)).Document;
    }

    [Theory]
    [InlineData("body{break-after:right}div+div{break-before:page}")]
    [InlineData("div+div{break-before:left;break-after:right}")]
    public void FinalExitDoesNotChangeTheEmptyPagesSide(string rules) {
        var rendered = Print("<!doctype html><style>@page{size:200px;margin:10px}body{margin:0}" +
            rules + "</style><div>A</div><div></div>");
        Assert.Equal(new[] { "A", "" },
            rendered.Pages.Select(page => string.Concat(page.Visuals.OfType<HtmlRenderText>().Select(run => run.Text)).Trim()));
    }

    [Fact]
    public void FinalEntryRetainsThePrecedingSiblingsPageSide() {
        var rendered = Print("<!doctype html><style>@page{size:200px;margin:10px}body{margin:0}</style>" +
            "<div style='break-after:right'>A</div><div style='break-before:page'></div>");
        Assert.Equal(new[] { "A", "", "" },
            rendered.Pages.Select(page => string.Concat(page.Visuals.OfType<HtmlRenderText>().Select(run => run.Text)).Trim()));
    }

    [Fact]
    public void FlexGapDoesNotRepeatAnAlreadyConsumedPageBreak() {
        var rendered = Print("<!doctype html><style>@page{size:200px;margin:10px}" +
            "body{margin:0;display:flex;flex-direction:column;gap:20px}</style>" +
            "<div style='height:20px;break-after:page'>A</div><div style='break-before:page'></div>");
        Assert.Equal(new[] { "A", "" },
            rendered.Pages.Select(page => string.Concat(page.Visuals.OfType<HtmlRenderText>().Select(run => run.Text)).Trim()));
    }
}
