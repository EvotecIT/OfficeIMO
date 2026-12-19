using OfficeIMO.Html;
using Xunit;

namespace OfficeIMO.Tests;

public partial class Html {
    [Fact]
    public void InvalidEscapeAfterIdentifierLeavesPrefixForSinglePassCssScanning() {
        string identifier = new string('a', 8_192) + "\\\n";
        int cursor = 0;
        Assert.True(HtmlCssIdentifierParser.TryRead(identifier, ref cursor, out string parsed));
        Assert.Equal(8_192, cursor);
        Assert.Equal(new string('a', 8_192), parsed);

        string css = ".chapter { --payload:" + identifier + "; color:red }";
        Assert.Equal(css, HtmlCssIdSelectorRewriter.Rewrite(css,
            new Dictionary<string, string>(), CancellationToken.None));
    }

    [Fact]
    public void SelectorRewriteRejectsAggregateHashExpansionBeforeBuildingOutput() {
        string source = string.Concat(Enumerable.Repeat("#old{color:red}", 40));
        Assert.Throws<OfficeIMO.OfficeLimitExceededException>(() => HtmlCssIdSelectorRewriter.Rewrite(source,
            new Dictionary<string, string> { ["old"] = new string('x', 100) }, CancellationToken.None,
            maximumOutputCharacters: 1_000));
    }

    [Fact]
    public void SelectorRewriteRejectsAggregateAttributeExpansionBeforeBuildingOutput() {
        string source = string.Concat(Enumerable.Repeat("[name=old]{color:red}", 40));
        Assert.Throws<OfficeIMO.OfficeLimitExceededException>(() => HtmlCssIdSelectorRewriter.Rewrite(source,
            new Dictionary<string, string>(), CancellationToken.None,
            (_, _, _, _) => HtmlCssAttributeSelectorEdit.Exact(new[] { "first", "second", "third" }),
            maximumOutputCharacters: 1_000));
    }

    [Theory]
    [InlineData("url(images/*literal/icon.png)")]
    [InlineData("\\75 rl(images/*literal/\\)icon.png)")]
    [InlineData("url(\"icon.png\"/* ) {{{ */)")]
    [InlineData("fn([url(images/*literal/icon.png)], {value:'#heading'})")]
    public void NestedSelectorRewritePreservesUrlTokensInsideDeclarationValues(string value) {
        string css = ".chapter { --asset:" + value + "; & #heading {color:red;} }";
        string result = HtmlCssIdSelectorRewriter.Rewrite(css,
            new Dictionary<string, string> { ["heading"] = "second-heading" }, CancellationToken.None);
        Assert.Equal(css.Replace("& #heading", "& #second-heading"), result);
    }
    [Fact]
    public void ExpandedAttributeAlternativesPreserveMatchingAndClassSpecificity() {
        string css = HtmlCssIdSelectorRewriter.Rewrite("[name=old] {font-weight:700} .later {font-weight:400}",
            new Dictionary<string, string>(), CancellationToken.None,
            (_, _, _, _) => HtmlCssAttributeSelectorEdit.Exact(new[] { "first", "second" }));
        var document = HtmlDocumentParser.ParseDocument("<style>" + css + "</style><p name='first'>First</p><p name='second' class='later'>Second</p><p name='other'>Other</p>");
        var styles = HtmlComputedStyleEngine.Compute(document);
        var paragraphs = document.QuerySelectorAll("p");
        Assert.Equal("700", styles[paragraphs[0]].GetValue("font-weight"));
        Assert.Equal("400", styles[paragraphs[1]].GetValue("font-weight"));
        Assert.NotEqual("700", styles[paragraphs[2]].GetValue("font-weight"));
    }

    [Fact]
    public void IntroducedHashIdentifiersStayNonmatchingIncludingInsideNegation() {
        const string source = "#revised {font-weight:900} :not(#revised) {color:green} #original {font-weight:700} .later {font-weight:400}";
        string css = HtmlCssIdSelectorRewriter.Rewrite(source,
            new Dictionary<string, string> { ["original"] = "revised" }, CancellationToken.None);
        var before = HtmlDocumentParser.ParseDocument("<style>" + source + "</style><p id='original' class='later'>Text</p>");
        var after = HtmlDocumentParser.ParseDocument("<style>" + css + "</style><p id='revised' class='later'>Text</p>");
        var original = HtmlComputedStyleEngine.Compute(before)[before.QuerySelector("p")!];
        var repaired = HtmlComputedStyleEngine.Compute(after)[after.QuerySelector("p")!];
        Assert.Equal("700", repaired.GetValue("font-weight"));
        Assert.Equal(original.GetValue("color"), repaired.GetValue("color"));
        Assert.Equal(original.GetValue("font-weight"), repaired.GetValue("font-weight"));
    }

    [Fact]
    public void PartialIdComparisonRequiresDocumentEvidence() {
        Assert.Throws<NotSupportedException>(() => HtmlCssIdSelectorRewriter.Rewrite("[id^=old] {color:red}",
            new Dictionary<string, string> { ["old"] = "new" }, CancellationToken.None));
    }
}
