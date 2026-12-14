using OfficeIMO.Adf;
using OfficeIMO.Markdown;
using Xunit;

namespace OfficeIMO.Adf.Tests;

public sealed class AdfResourceContractsTests {
    [Fact]
    public void ConversionsApplyTheLossPolicyAndOutputLimit() {
        var document = new AdfDocument(new[] { new AdfNode("paragraph") { Content = { AdfNode.TextNode("zażółć") } } });
        var strict = new AdfConversionOptions { LossPolicy = OfficeLossPolicy.Fail };
        Assert.False(AdfConverter.ToMarkdown(document, strict).HasLoss);
        Assert.Throws<OfficeConversionException>(() => AdfConverter.ToHtml(document, options: strict));
        Assert.Equal("MaxOutputBytes", Assert.Throws<OfficeLimitExceededException>(() => AdfConverter.ToMarkdown(document, new AdfConversionOptions { MaxOutputBytes = 6 })).LimitName);
    }

    [Fact]
    public void MutableMarkdownInputIsCheckedBeforeRecursiveConversion() {
        var quote = new QuoteBlock(Array.Empty<string>());
        var document = MarkdownDocument.Create();
        document.Add(quote);
        quote.ChildBlocks.Add(quote);
        Assert.Throws<InvalidOperationException>(() => AdfConverter.FromMarkdown(document));

        var normal = MarkdownDocument.Create().Paragraph("text");
        Assert.Throws<InvalidDataException>(() => AdfConverter.FromMarkdown(normal, new AdfConversionOptions { Limits = { MaxNodes = 1 } }));
        Assert.Throws<InvalidDataException>(() => AdfConverter.FromMarkdown(normal, new AdfConversionOptions { Limits = { MaxDepth = 1 } }));
    }

    [Fact]
    public void JsonInputBudgetUsesUtf8Bytes() {
        const string json = "{\"version\":1,\"type\":\"doc\",\"content\":[{\"type\":\"paragraph\",\"content\":[{\"type\":\"text\",\"text\":\"🙂\"}]}]}";
        Assert.Throws<InvalidDataException>(() => AdfDocument.Parse(json, new AdfProcessingOptions { MaxInputBytes = json.Length }));
        Assert.Single(AdfDocument.Parse(json, new AdfProcessingOptions { MaxInputBytes = System.Text.Encoding.UTF8.GetByteCount(json) }).Content);
    }

    [Fact]
    public void NativeAndProjectionOperationsRejectCyclesWithoutRecursing() {
        var paragraph = new AdfNode("paragraph");
        paragraph.Content.Add(paragraph);
        var document = new AdfDocument(new[] { paragraph });
        Assert.Throws<InvalidDataException>(() => document.ToJson());
        Assert.Contains(document.Validate().Issues, issue => issue.Code == "ADF_CYCLIC_CONTENT");
        Assert.Throws<InvalidDataException>(() => AdfConverter.ToMarkdown(document));
    }

    [Fact]
    public void RepeatedReferencesAreAllowedAndConsumeTheNodeBudget() {
        var paragraph = new AdfNode("paragraph");
        var document = new AdfDocument(new[] { paragraph, paragraph });
        Assert.Contains("paragraph", document.ToJson(new AdfProcessingOptions { MaxNodes = 2 }));
        Assert.Throws<InvalidDataException>(() => document.ToJson(new AdfProcessingOptions { MaxNodes = 1 }));
    }

    [Fact]
    public void DepthAndTextLimitsApplyToTheMutableModel() {
        var outer = new AdfNode("paragraph");
        outer.Content.Add(AdfNode.TextNode("abcd"));
        var document = new AdfDocument(new[] { outer });
        Assert.Contains(document.Validate(new AdfProcessingOptions { MaxDepth = 1 }).Issues, issue => issue.Code == "ADF_CONTENT_DEPTH_EXCEEDED");
        Assert.Throws<InvalidDataException>(() => AdfConverter.ToMarkdown(document, new AdfConversionOptions { Limits = { MaxTextCharacters = 3 } }));
    }

    [Fact]
    public void OutputLimitsRejectRatherThanTruncateResults() {
        var document = new AdfDocument(new[] { new AdfNode("paragraph") { Content = { AdfNode.TextNode("abc") } } });
        Assert.Equal("MaxOutputBytes", Assert.Throws<OfficeLimitExceededException>(() => document.ToJson(new AdfProcessingOptions { MaxOutputBytes = 20 })).LimitName);
        Assert.Equal("ADF_OUTPUT_LIMIT_EXCEEDED", Assert.Single(document.Validate(new AdfValidationOptions { Profile = AdfValidationProfile.FullSchema, MaxOutputBytes = 20 }).Issues).Code);
        Assert.Throws<InvalidDataException>(() => AdfConverter.ToMarkdown(document, new AdfConversionOptions { Limits = { MaxOutputCharacters = 2 } }));
        Assert.Throws<InvalidDataException>(() => AdfConverter.FromMarkdown("abcd", new AdfConversionOptions { Limits = { MaxInputBytes = 3 } }));
    }

    [Fact]
    public void SemanticFallbackAndUnknownJsonTextShareTheTextBudget() {
        var node = new AdfNode("mention").SetAttribute("text", "long label");
        var document = new AdfDocument(new[] { new AdfNode("paragraph") { Content = { node } } });
        Assert.Throws<InvalidDataException>(() => AdfConverter.ToMarkdown(document, new AdfConversionOptions { Limits = { MaxTextCharacters = 3 } }));
        Assert.Throws<InvalidDataException>(() => document.ToJson(new AdfProcessingOptions { MaxTextCharacters = 3 }));
    }

    [Fact]
    public void CanceledOperationsStopBeforeParsingTraversingOrWriting() {
        using var source = new CancellationTokenSource();
        source.Cancel();
        var limits = new AdfProcessingOptions();
        var document = new AdfDocument();
        Assert.Throws<OperationCanceledException>(() => AdfDocument.Parse("{}", limits, source.Token));
        Assert.Throws<OperationCanceledException>(() => document.Validate(limits, source.Token));
        Assert.Throws<OperationCanceledException>(() => document.ToJson(limits, cancellationToken: source.Token));
        Assert.Throws<OperationCanceledException>(() => AdfConverter.ToMarkdown(document, cancellationToken: source.Token));
        Assert.Throws<OperationCanceledException>(() => AdfConverter.FromMarkdown("text", cancellationToken: source.Token));
    }
}
