using System.Text.Json;
using OfficeIMO.Adf;
using OfficeIMO.Markdown;
using Xunit;

namespace OfficeIMO.Adf.Tests;

public sealed class AdfProcessingIntegrationTests {
    [Fact]
    public void SharedProcessingTypeRetainsTheSelectedFullSchemaProfile() {
        var document = AdfDocument.Create(new[] { new AdfNode("vendorFutureBlock") });
        AdfProcessingOptions options = new AdfValidationOptions { Profile = AdfValidationProfile.FullSchema };
        Assert.False(document.Validate(options).IsValid);
    }

    [Theory]
    [InlineData(AdfValidationProfile.ForwardCompatible)]
    [InlineData(AdfValidationProfile.FullSchema)]
    public void ValidationProfilesUseCallerGraphLimits(AdfValidationProfile profile) {
        var document = AdfDocument.Create(new[] { new AdfNode("paragraph", new[] { AdfNode.TextNode("text") }) });
        var options = new AdfValidationOptions { Profile = profile, MaxDepth = 1 };
        Assert.Contains(document.Validate(options).Issues, issue => issue.Code == "ADF_CONTENT_DEPTH_EXCEEDED");
        options.MaxDepth = 64; options.MaxNodes = 1;
        Assert.Contains(document.Validate(options).Issues, issue => issue.Code == "ADF_NODE_LIMIT_EXCEEDED");
        options.MaxNodes = 100; options.MaxTextCharacters = 3;
        Assert.Contains(document.Validate(options).Issues, issue => issue.Code == "ADF_TEXT_LIMIT_EXCEEDED");
    }

    [Theory]
    [InlineData(AdfValidationProfile.ForwardCompatible, true)]
    [InlineData(AdfValidationProfile.ForwardCompatible, false)]
    [InlineData(AdfValidationProfile.FullSchema, true)]
    [InlineData(AdfValidationProfile.FullSchema, false)]
    public void DestinationPoliciesStopWhenTextLimitsLeaveDescendantsUnchecked(AdfValidationProfile profile, bool rootText) {
        foreach (string unsafeContent in new[] { "null-node", "null-mark", "cycle" }) {
            var paragraph = new AdfNode("paragraph") { Text = rootText ? null : "oversized" };
            if (unsafeContent == "cycle") paragraph.AddContent(paragraph);
            else if (unsafeContent == "null-node") paragraph.AddContent(null!);
            else paragraph.AddContent(AdfNode.TextNode("child", new AdfMark[] { null! }));
            var document = AdfDocument.Create(new[] { paragraph });
            using var metadata = JsonDocument.Parse("\"oversized\"");
            if (rootText) document.SetExtensionData("vendorMetadata", metadata.RootElement.Clone());
            // A watchdog prevents a regressed destination walker from hanging on the cyclic fixture.
            using var watchdog = new CancellationTokenSource(TimeSpan.FromSeconds(5));
            var result = document.Validate(new AdfValidationOptions {
                Profile = profile, MaxTextCharacters = 1,
                DestinationPolicy = new AdfDestinationPolicy("unrestricted-test-destination")
            }, watchdog.Token);
            Assert.False(result.IsValid);
            Assert.Equal("ADF_TEXT_LIMIT_EXCEEDED", Assert.Single(result.Issues).Code);
        }
    }

    [Theory]
    [InlineData(AdfValidationProfile.ForwardCompatible)]
    [InlineData(AdfValidationProfile.FullSchema)]
    public void ValidationHonorsTheCancellationToken(AdfValidationProfile profile) {
        using var cancelled = new CancellationTokenSource();
        cancelled.Cancel();
        Assert.Throws<OperationCanceledException>(() =>
            AdfDocument.Create().Validate(new AdfValidationOptions { Profile = profile }, cancelled.Token));
    }

    [Fact]
    public void HigherConfiguredDepthWorksForNativeAndFullSchemaValidation() {
        var inner = new AdfNode("paragraph", new[] { AdfNode.TextNode("Deep") });
        for (int index = 0; index < 35; index++) {
            var item = new AdfNode("listItem", new[] { new AdfNode("paragraph") });
            if (inner.Type == "paragraph") { item.RemoveContent(item.Content[0]); item.AddContent(inner); }
            else item.AddContent(inner);
            inner = new AdfNode("bulletList", new[] { item });
        }
        var document = AdfDocument.Create(new[] { inner });
        Assert.Contains(document.Validate().Issues, issue => issue.Code == "ADF_CONTENT_DEPTH_EXCEEDED");
        var options = new AdfValidationOptions { Profile = AdfValidationProfile.FullSchema, MaxDepth = 80 };
        Assert.True(document.Validate(options).IsValid);
        Assert.True(AdfDocument.Parse(document.ToJson(new AdfSaveOptions { Limits = { MaxDepth = 80 } }), new AdfLoadOptions { MaxDepth = 80 }).Validate(options).IsValid);
    }

    [Fact]
    public void ExtensionResolverGraphsAreCheckedBeforeRendering() {
        var quote = new QuoteBlock(Array.Empty<string>());
        var projection = MarkdownDocument.Create();
        projection.Add(quote);
        quote.AddChildBlock(quote);
        var document = AdfDocument.Create(new[] { new AdfNode("extension") });
        Assert.Throws<InvalidOperationException>(() => AdfCapture.ToMarkdown(document, new AdfMarkdownExportOptions {
            ExtensionResolver = _ => projection
        }));
    }

    [Fact]
    public void MultipleNestedTaskBlocksReceiveDistinctStablePaths() {
        var outer = ListItem.Task("Outer");
        outer.AddNestedBlock(new UnorderedListBlock(new[] { ListItem.Task("First") }));
        outer.AddNestedBlock(new UnorderedListBlock(new[] { ListItem.Task("Second") }));
        var source = MarkdownDocument.Create();
        source.Add(new UnorderedListBlock(new[] { outer }));
        var result = AdfCapture.FromMarkdown(source, new MarkdownAdfExportOptions { LocalIdFactory = path => path });
        var root = Assert.Single(result.Value.Content);
        var nodes = new[] { root }.Concat(root.Content).Concat(root.Content.Where(node => node.Type == "taskList").SelectMany(node => node.Content));
        var identities = nodes.Select(node => node.GetStringAttribute("localId")).ToArray();
        Assert.Equal(6, identities.Length);
        Assert.Equal(identities.Length, identities.Distinct().Count());
        Assert.True(result.Value.Validate(new AdfValidationOptions { Profile = AdfValidationProfile.FullSchema }).IsValid);
    }
}
