using OfficeIMO.Html;
using OfficeIMO.Html.Pdf;
using OfficeIMO.Word.Html;
using Xunit;

namespace OfficeIMO.Tests;

public partial class Html {
    [Fact]
    public void CssUrlRewriteChecksAggregateExpansionBeforeBuildingOutput() {
        string css = string.Concat(Enumerable.Repeat("a{background:url(x)}", 32));
        Assert.Throws<OfficeIMO.OfficeLimitExceededException>(() => HtmlResourcePipeline.RewriteCssResourceUrls(css,
            (value, _) => value == "x" ? new string('y', 100) : value,
            includeFragmentReferences: false, maximumOutputCharacters: 1_000));

        string rewritten = HtmlResourcePipeline.RewriteCssResourceUrls(css,
            (value, _) => value == "x" ? "y" : value,
            includeFragmentReferences: false, maximumOutputCharacters: 1_000);
        Assert.Equal(css.Replace("url(x)", "url(\"y\")"), rewritten);
    }

    [Fact]
    public void CommentMaskingSkipsPathologicalUrlTextInsideAComment() {
        string css = "/*url(" + new string(' ', 2_048) + "*/ a {background:url(icon.png)}";
        string rewritten = HtmlResourcePipeline.RewriteCssResourceUrls(css,
            (value, _) => value == "icon.png" ? "new.png" : value);

        Assert.Equal(css.Replace("url(icon.png)", "url(\"new.png\")"), rewritten);
    }

    [Theory]
    [InlineData("url(images/*literal/icon.png)")]
    [InlineData("u\\72 l(images/*literal/icon.png)")]
    [InlineData("url(images/*literal/\\)icon.png)")]
    public void UrlPathCommentCharactersDoNotHideFollowingRuleBlocks(string url) {
        string css = "a { background: " + url + "; } @media screen { b { color: red; } }";
        var blocks = HtmlCssRuleBlockScanner.Scan(css, new HtmlCssProcessingBudget(null));
        Assert.Equal(3, blocks.Count);
        Assert.Equal(css.IndexOf('}'), blocks[css.IndexOf('{')]);
        Assert.Equal(css.LastIndexOf('}'), blocks[css.IndexOf('{', css.IndexOf("@media", StringComparison.Ordinal))]);
    }

    // The CSS provider follows nesting recursively and running out of stack ends the process, so each of these would stop
    // the test run rather than fail a test.
    [Theory]
    [InlineData("p{width:calc(", "(", ")", ")}")]
    [InlineData("@font-face{font-family:f;src:url(data:font/ttf;base64,AAEA)}p{width:calc(", "(", ")", ")}")]
    [InlineData("", "@media all{", "}", "")]
    [InlineData("", "@layer a{", "}", "")]
    [InlineData("p{", "&{", "}", "}")]
    [InlineData("@media ", "(", ")", "{p{color:red}}")]
    [InlineData("@supports ", "not (", ")", "{p{color:red}}")]
    [InlineData("@supports ", "not ", "", "(color:red){p{color:red}}")]
    [InlineData("@import url(a.css) supports(", "(", ")", ");")]
    [InlineData("p{background:url(/*);width:calc(", "(", ")", ")}/**/")]
    [InlineData("/*'*/p{width:calc(", "(", ")", ")}")]
    public void DeeplyNestedCssDoesNotExhaustTheStack(string before, string open, string close, string after) {
        const int depth = 20_000;
        string css = before + string.Concat(Enumerable.Repeat(open, depth)) + "x" + string.Concat(Enumerable.Repeat(close, depth)) + after;
        string html = "<html><head><style>" + css + "</style></head><body><p>Kept</p></body></html>";

        HtmlActiveMediaFilter.Filter(html, HtmlCssMediaContext.Screen);
        // Refusing the document and converting it are both fine.
        try {
            HtmlConversionDocument.Parse(html).ToPdf();
        } catch (OfficeLimitExceededException exception) {
            Assert.Equal(nameof(HtmlConversionLimits.MaxCssNestingDepth), exception.LimitName);
        }
        try {
            HtmlConversionDocument.Parse(html).ToWord().Dispose();
        } catch (OfficeLimitExceededException exception) {
            Assert.Equal(nameof(HtmlConversionLimits.MaxCssNestingDepth), exception.LimitName);
        }
    }

    [Fact]
    public void ADeeplyNestedInlineValueIsIgnoredInWord() {
        string value = "calc(" + new string('(', 20_000) + "1px" + new string(')', 20_000) + ")";
        using var document = HtmlConversionDocument.Parse("<p style=\"width:" + value + "\">Kept</p>").ToWord();
        Assert.Contains(document.Paragraphs, paragraph => paragraph.Text == "Kept");
    }

    [Theory]
    [InlineData(500, false)]
    [InlineData(20_000, true)]
    public void BracketsCloseOnlyTheirOwnKind(int pairs, bool nested) {
        // "(}" leaves the parenthesis open; "()" does not.
        string css = "p{width:" + string.Concat(Enumerable.Repeat(nested ? "(}" : "()", pairs)) + "}";
        Assert.Equal(nested, HtmlCssRuleBlockScanner.IsNestedDeeperThan(css, 256));
    }

    [Fact]
    public void AnEscapedCrLfContinuesAStringWhileCountingNesting() {
        string css = "p{content:\"a\\\r\n" + new string('(', 300) + "\"}";
        Assert.False(HtmlCssRuleBlockScanner.IsNestedDeeperThan(css, 256));
    }

    [Theory]
    [InlineData(129)]
    [InlineData(130)]
    public void ASupportsConditionThatNestsTooDeepDoesNotApplyHoweverItIsNegated(int negations) {
        string condition = string.Concat(Enumerable.Repeat("not (", negations)) + "color:red" + new string(')', negations);
        Assert.False(HtmlComputedStyleEngine.IsApplicableSupports(condition));
    }

    [Fact]
    public void UrlPathCannotHideNestingBudgetViolationsInFollowingRules() {
        const string css = "a { background:url(images/*literal/icon.png); } @media screen { @supports (color:red) { b {color:red} } }";
        Assert.Throws<OfficeLimitExceededException>(() => HtmlResourcePipeline.BuildManifest("<style>" + css + "</style>",
            new HtmlResourcePipelineOptions { Limits = new HtmlConversionLimits { MaxCssNestingDepth = 2 } }));
    }

    [Theory]
    [InlineData("url/**/( { } )")]
    [InlineData("u/**/rl( { } )")]
    [InlineData("url(icon.png) /* { ignored } */ { }")]
    public void CommentsOutsideUrlTokensKeepTheirTokenBoundary(string css) {
        var blocks = HtmlCssRuleBlockScanner.Scan(css, new HtmlCssProcessingBudget(null));
        Assert.Single(blocks);
        Assert.Equal(css.LastIndexOf('}'), blocks.Values.Single());
    }

    [Theory]
    [InlineData("url(\"icon.png\"/* ) {{{ */)")]
    [InlineData("url( 'icon.png' /* ) {{{ */)")]
    public void QuotedUrlFunctionsRetainCommentsAfterTheirString(string url) {
        string css = "a {background:" + url + ";} b {color:red}";
        var blocks = HtmlCssRuleBlockScanner.Scan(css,
            new HtmlCssProcessingBudget(new HtmlConversionLimits { MaxCssNestingDepth = 1 }));
        Assert.Equal(2, blocks.Count);
        Assert.Equal(css.IndexOf(";} b", StringComparison.Ordinal) + 1, blocks[css.IndexOf('{')]);
    }

    [Theory]
    [InlineData("@font-face { }", true)]
    [InlineData("@font-face/**/{ }", true)]
    [InlineData("@font-face /* a */ /* b */ { }", true)]
    [InlineData(".x\\@font-face { }", false)]
    [InlineData("@font-face */ { }", false)]
    public void FontFaceBlocksAreRecognizedOnlyFromTheAtRuleToken(string css, bool expected) {
        Assert.Equal(expected, HtmlCssRuleBlockScanner.IsFontFaceBlock(css, css.IndexOf('{')));
    }

    [Fact]
    public void NestedMalformedFontFaceBlocksDoNotStopTheCascade() {
        string payload = new string('A', 2_048);
        HtmlConversionDocument document = HtmlConversionDocument.Parse(
            "<style>@font-face{font-family:A;@font-face{src:url(data:font/ttf;base64," + payload + ")}}"
            + " p{color:blue}</style><p>Text</p>");

        HtmlComputedStyle style = HtmlComputedStyleEngine.Compute(document)[document.Document.QuerySelector("p")!];

        Assert.Equal("rgba(0, 0, 255, 1)", style.GetValue("color"));
    }
}
