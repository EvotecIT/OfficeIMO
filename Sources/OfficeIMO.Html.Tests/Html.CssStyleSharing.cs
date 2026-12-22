using OfficeIMO.Html;
using Xunit;

namespace OfficeIMO.Tests;

public sealed class HtmlCssStyleSharingTests {
    [Fact]
    public void SiblingsWithEqualTagsAndAttributesKeepPositionalSelectors() {
        HtmlConversionDocument document = HtmlConversionDocument.Parse("""
            <style>td { padding: 2px; } td:first-child { color: red; }</style>
            <table><tr><td>A</td><td>B</td><td>C</td></tr></table>
            """);

        var styles = HtmlComputedStyleEngine.Compute(document);
        var cells = document.Document.QuerySelectorAll("td");

        Assert.Equal("rgba(255, 0, 0, 1)", styles[cells[0]].GetValue("color"));
        Assert.NotEqual("rgba(255, 0, 0, 1)", styles[cells[1]].GetValue("color"));
        Assert.Equal(styles[cells[1]].GetValue("color"), styles[cells[2]].GetValue("color"));
    }

    [Fact]
    public void CousinsWithEqualParentsKeepTheirAncestorSelectors() {
        HtmlConversionDocument document = HtmlConversionDocument.Parse("""
            <style>.warm td { color: red; } .cool td { color: blue; } td { padding: 2px; }</style>
            <table class="warm"><tr><td>A</td></tr></table>
            <table class="cool"><tr><td>B</td></tr></table>
            """);

        var styles = HtmlComputedStyleEngine.Compute(document);
        var cells = document.Document.QuerySelectorAll("td");

        Assert.Equal("rgba(255, 0, 0, 1)", styles[cells[0]].GetValue("color"));
        Assert.Equal("rgba(0, 0, 255, 1)", styles[cells[1]].GetValue("color"));
    }

    [Fact]
    public void DescendantsKeepWhatPositionalSelectorsGiveTheirAncestors() {
        HtmlConversionDocument document = HtmlConversionDocument.Parse("""
            <style>tr:last-child { color: red; } tr:last-child td b { font-style: italic; } td { padding: 2px; }</style>
            <table><tbody><tr><td><b>A</b><i>B</i></td></tr><tr><td><b>C</b><i>D</i></td></tr></tbody></table>
            """);

        var styles = HtmlComputedStyleEngine.Compute(document);
        var bold = document.Document.QuerySelectorAll("b");
        var plain = document.Document.QuerySelectorAll("i");

        Assert.NotEqual("rgba(255, 0, 0, 1)", styles[plain[0]].GetValue("color"));
        Assert.Equal("rgba(255, 0, 0, 1)", styles[plain[1]].GetValue("color"));
        Assert.NotEqual("italic", styles[bold[0]].GetValue("font-style"));
        Assert.Equal("italic", styles[bold[1]].GetValue("font-style"));
    }
}
