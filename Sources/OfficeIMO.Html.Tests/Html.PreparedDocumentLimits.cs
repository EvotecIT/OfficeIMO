using OfficeIMO.Html;
using OfficeIMO.Html.Dom;
using OfficeIMO.Html.Providers;
using Xunit;

namespace OfficeIMO.Tests;

public sealed class HtmlPreparedDocumentLimitTests {
    [Fact]
    public void PreparedStylesUseTheSameDefaultCssBudgetAsRawInput() {
        int rules = HtmlConversionLimits.UntrustedDefaults.MaxCssRules!.Value + 1;
        string source = "<style>" + string.Concat(Enumerable.Repeat(".used{color:red}", rules)) + "p{color:blue}</style><p class='used'>Text</p>";
        HtmlDocument owned = AngleSharpHtmlParser.Instance.ParseDocument(source, new HtmlParseOptions());
        Assert.Equal("MaxCssRules", Assert.Throws<OfficeLimitExceededException>(() => HtmlComputedStyleEngine.Compute(owned)).LimitName);
        Assert.Equal("MaxCssRules", Assert.Throws<OfficeLimitExceededException>(() => HtmlComputedStyleEngine.Compute(owned,
            new HtmlComputedStyleOptions())).LimitName);
        Assert.Equal("MaxCssRules", Assert.Throws<OfficeLimitExceededException>(() => HtmlComputedStyleEngine.Compute(source)).LimitName);
    }

    [Fact]
    public void PreparedStylesBoundExaminedSelectorsEvenWhenNoneCanMatch() {
        const string source = "<style>.absentA{color:red}.absentB{color:blue}.absentC{color:green}</style><p>Text</p>";
        var options = new HtmlConversionDocumentOptions {
            Limits = new HtmlConversionLimits { MaxCssRuleCandidates = 2 }
        };
        HtmlConversionDocument document = HtmlConversionDocument.Parse(source, options);
        Assert.Equal(nameof(HtmlConversionLimits.MaxCssRuleCandidates),
            Assert.Throws<OfficeLimitExceededException>(() => _ = document.StyleSummary).LimitName);
    }

    [Fact]
    public void PreparedConversionStylesUseTheCallersCssAndTreeBudgets() {
        const string source = "<style>p{color:blue} p{font-weight:bold}</style><p>Text</p>";
        var limited = HtmlConversionDocument.Parse(source, new HtmlConversionDocumentOptions {
            Limits = new HtmlConversionLimits { MaxCssRules = 1 }
        });
        Assert.Equal("MaxCssRules", Assert.Throws<OfficeLimitExceededException>(() => HtmlComputedStyleEngine.Compute(limited)).LimitName);
        var trusted = HtmlConversionDocument.FromDocument(limited.Document, HtmlConversionDocumentOptions.CreateTrustedProfile());
        Assert.Equal("bold", HtmlComputedStyleEngine.Compute(trusted)[trusted.Document.QuerySelector("p")!].GetValue("font-weight"));
        Assert.Equal("MaxHtmlNodes", Assert.Throws<OfficeLimitExceededException>(() => HtmlConversionDocument.FromDocument(limited.Document,
            new HtmlConversionDocumentOptions { Limits = new HtmlConversionLimits { MaxHtmlNodes = 2 } })).LimitName);
    }
}
