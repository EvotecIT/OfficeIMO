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
        var options = new HtmlRenderOptions();
        options.UseBrowserUserAgentStyles();
        var rendered = HtmlRenderEngine.Execute(HtmlConversionDocument.Parse(html),
            HtmlRenderRequest.Create(HtmlRenderIntentProfile.PrintPaged, HtmlRenderEncoder.DisplayList, options)).Document;
        Assert.Equal(emptyBlock ? new[] { "A", "B", "" } : new[] { "A", "B" },
            rendered.Pages.Select(page => string.Concat(page.Visuals.OfType<HtmlRenderText>().Select(run => run.Text)).Trim()));
    }
}
