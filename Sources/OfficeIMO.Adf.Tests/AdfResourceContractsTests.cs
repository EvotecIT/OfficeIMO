using OfficeIMO.Adf;
using OfficeIMO.Markdown;
using Xunit;

namespace OfficeIMO.Adf.Tests;

public sealed class AdfResourceContractsTests {
    [Fact]
    public void ConversionsApplyTheLossPolicyAndOutputLimit() {
        var document = AdfDocument.Create().Content(new[] { new AdfNode("paragraph") { Content = { AdfNode.TextNode("zażółć") } } });
        Assert.False(AdfCapture.ToMarkdown(document, new AdfMarkdownExportOptions { LossPolicy = OfficeLossPolicy.Fail }).HasLoss);
        Assert.Throws<OfficeConversionException>(() => document.ToHtml(new AdfHtmlExportOptions { LossPolicy = OfficeLossPolicy.Fail }));
        Assert.Equal("MaxOutputBytes", Assert.Throws<OfficeLimitExceededException>(() => document.ToMarkdown(new AdfMarkdownExportOptions { MaxOutputBytes = 6 })).LimitName);
    }

    [Fact]
    public void MutableMarkdownInputIsCheckedBeforeRecursiveConversion() {
        var quote = new QuoteBlock(Array.Empty<string>());
        var document = MarkdownDocument.Create();
        document.Add(quote);
        quote.ChildBlocks.Add(quote);
        Assert.Throws<InvalidOperationException>(() => AdfCapture.FromMarkdown(document));

        var normal = MarkdownDocument.Create();
        normal.AddParagraph("text");
        Assert.Throws<InvalidDataException>(() => normal.ToAdf(new MarkdownAdfExportOptions { Limits = { MaxNodes = 1 } }));
        Assert.Throws<InvalidDataException>(() => normal.ToAdf(new MarkdownAdfExportOptions { Limits = { MaxDepth = 1 } }));
    }

    [Fact]
    public void JsonInputBudgetUsesUtf8Bytes() {
        const string json = "{\"version\":1,\"type\":\"doc\",\"content\":[{\"type\":\"paragraph\",\"content\":[{\"type\":\"text\",\"text\":\"🙂\"}]}]}";
        Assert.Throws<InvalidDataException>(() => AdfDocument.Parse(json, new AdfLoadOptions { MaxInputBytes = json.Length }));
        Assert.Single(AdfDocument.Parse(json, new AdfLoadOptions { MaxInputBytes = System.Text.Encoding.UTF8.GetByteCount(json) }).Content);
    }

    [Fact]
    public void NativeAndProjectionOperationsRejectCyclesWithoutRecursing() {
        var paragraph = new AdfNode("paragraph");
        paragraph.Content.Add(paragraph);
        var document = AdfDocument.Create().Content(new[] { paragraph });
        Assert.Throws<InvalidDataException>(() => document.ToJson());
        Assert.Contains(document.Validate().Issues, issue => issue.Code == "ADF_CYCLIC_CONTENT");
        Assert.Throws<InvalidDataException>(() => AdfCapture.ToMarkdown(document));
    }

    [Fact]
    public void RepeatedReferencesAreAllowedAndConsumeTheNodeBudget() {
        var paragraph = new AdfNode("paragraph");
        var document = AdfDocument.Create().Content(new[] { paragraph, paragraph });
        Assert.Contains("paragraph", document.ToJson(new AdfSaveOptions { Limits = { MaxNodes = 2 } }));
        Assert.Throws<InvalidDataException>(() => document.ToJson(new AdfSaveOptions { Limits = { MaxNodes = 1 } }));
    }

    [Fact]
    public void DepthAndTextLimitsApplyToTheMutableModel() {
        var outer = new AdfNode("paragraph");
        outer.Content.Add(AdfNode.TextNode("abcd"));
        var document = AdfDocument.Create().Content(new[] { outer });
        Assert.Contains(document.Validate(new AdfProcessingOptions { MaxDepth = 1 }).Issues, issue => issue.Code == "ADF_CONTENT_DEPTH_EXCEEDED");
        Assert.Throws<InvalidDataException>(() => document.ToMarkdown(new AdfMarkdownExportOptions { Limits = { MaxTextCharacters = 3 } }));
    }

    [Fact]
    public void OutputLimitsRejectRatherThanTruncateResults() {
        var document = AdfDocument.Create().Content(new[] { new AdfNode("paragraph") { Content = { AdfNode.TextNode("abc") } } });
        Assert.Equal("MaxOutputBytes", Assert.Throws<OfficeLimitExceededException>(() => document.ToJson(new AdfSaveOptions { Limits = { MaxOutputBytes = 20 } })).LimitName);
        Assert.Equal("MaxOutputBytes", Assert.Throws<OfficeLimitExceededException>(() => document.ToJson(new AdfSaveOptions { MaxOutputBytes = 20 })).LimitName);
        Assert.Equal("ADF_OUTPUT_LIMIT_EXCEEDED", Assert.Single(document.Validate(new AdfValidationOptions { Profile = AdfValidationProfile.FullSchema, MaxOutputBytes = 20 }).Issues).Code);
        Assert.Throws<InvalidDataException>(() => document.ToMarkdown(new AdfMarkdownExportOptions { Limits = { MaxOutputCharacters = 2 } }));
    }

    [Fact]
    public void SemanticFallbackAndUnknownJsonTextShareTheTextBudget() {
        var node = new AdfNode("mention").SetAttribute("text", "long label");
        var document = AdfDocument.Create().Content(new[] { new AdfNode("paragraph") { Content = { node } } });
        Assert.Throws<InvalidDataException>(() => document.ToMarkdown(new AdfMarkdownExportOptions { Limits = { MaxTextCharacters = 3 } }));
        Assert.Throws<InvalidDataException>(() => document.ToJson(new AdfSaveOptions { Limits = { MaxTextCharacters = 3 } }));
    }

    [Fact]
    public void CanceledOperationsStopBeforeParsingTraversingOrWriting() {
        using var source = new CancellationTokenSource();
        source.Cancel();
        var limits = new AdfProcessingOptions();
        var document = AdfDocument.Create();
        Assert.Throws<OperationCanceledException>(() => AdfDocument.Parse("{}", new AdfLoadOptions(), source.Token));
        Assert.Throws<OperationCanceledException>(() => document.Validate(limits, source.Token));
        Assert.Throws<OperationCanceledException>(() => document.ToJson(new AdfSaveOptions(), cancellationToken: source.Token));
        Assert.Throws<OperationCanceledException>(() => AdfCapture.ToMarkdown(document, cancellationToken: source.Token));
        Assert.Throws<OperationCanceledException>(() => AdfCapture.FromMarkdown("text", cancellationToken: source.Token));
    }
}
