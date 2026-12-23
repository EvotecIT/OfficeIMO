using OfficeIMO.Markdown;
using Xunit;

namespace OfficeIMO.Adf.Tests;

public sealed class AdfVisibleContentTests {
    [Theory]
    [InlineData("> # Heading")]
    [InlineData("> > Nested quote")]
    [InlineData("> ---")]
    public void QuotedBlocksUseSchemaValidVisibleFallbacks(string markdown) {
        var result = AdfCapture.FromMarkdown(markdown);
        Assert.True(result.Value.Validate(new AdfValidationOptions { Profile = AdfValidationProfile.FullSchema }).IsValid);
        Assert.Contains(result.Report.Diagnostics, issue => issue.Code == "MARKDOWN_CONTEXT_FALLBACK");
        Assert.NotEmpty(AdfCapture.ToMarkdown(result.Value).Value);
    }
    [Fact]
    public void NativeInlineMetadataHasVisibleContentAndExplicitLoss() {
        var paragraph = new AdfNode("paragraph");
        paragraph.AddContent(new AdfNode("mention").SetAttribute("id", "person").SetAttribute("text", "@Jane"));
        paragraph.AddContent(new AdfNode("emoji").SetAttribute("shortName", ":smile:").SetAttribute("text", "🙂"));
        paragraph.AddContent(new AdfNode("status").SetAttribute("text", "Approved"));
        paragraph.AddContent(new AdfNode("date").SetAttribute("timestamp", "0"));
        paragraph.AddContent(new AdfNode("inlineCard").SetAttribute("url", "https://example.test/item"));
        var document = AdfDocuments.Of(new[] { paragraph });
        string native = document.ToJson();
        var result = AdfCapture.ToMarkdown(document);
        Assert.Contains("@Jane", result.Value);
        Assert.Contains("🙂", result.Value);
        Assert.Contains("Approved", result.Value);
        Assert.Contains("1970-01-01", result.Value);
        Assert.Contains("https://example.test/item", result.Value);
        Assert.True(result.Report.HasLoss);
        Assert.Equal(native, document.ToJson());
    }

    [Fact]
    public void DatesFollowTheCultureOfTheExport() {
        var paragraph = new AdfNode("paragraph");
        paragraph.AddContent(new AdfNode("date").SetAttribute("timestamp", "1798070400000"));
        var document = AdfDocuments.Of(new[] { paragraph });
        var german = System.Globalization.CultureInfo.GetCultureInfo("de-DE");

        Assert.Contains("2026-12-24", document.ToMarkdown().ToMarkdown());
        Assert.Contains("24.12.2026", document.ToMarkdown(new AdfMarkdownExportOptions { Culture = german }).ToMarkdown());
        Assert.Contains("24.12.2026", document.ToHtml(new AdfHtmlExportOptions { Culture = german }));
        // The Hijri calendar has no date this early, so the ISO form stays.
        paragraph.Content[0].SetAttribute("timestamp", "-62135596800000");
        Assert.Contains("0001-01-01", document.ToMarkdown(new AdfMarkdownExportOptions { Culture = System.Globalization.CultureInfo.GetCultureInfo("ar-SA") }).ToMarkdown());
    }

    [Fact]
    public void NestedTasksMediaAndRichTableCellsKeepTheirVisibleContent() {
        AdfNode Task(string id, string text) => new AdfNode("taskItem", new[] { AdfNode.TextNode(text) }).SetAttribute("localId", id).SetAttribute("state", "DONE");
        var tasks = new AdfNode("taskList").SetAttribute("localId", "list");
        tasks.AddContent(Task("parent", "Parent"));
        tasks.AddContent(new AdfNode("taskList", new[] { Task("child", "Child") }).SetAttribute("localId", "child-list"));
        var image = new AdfNode("mediaSingle", new[] { new AdfNode("media").SetAttribute("type", "external").SetAttribute("url", "https://example.test/image.png").SetAttribute("alt", "Image") });
        var cellParagraph = new AdfNode("paragraph", new[] { AdfNode.TextNode("Inside table") });
        var cellList = new AdfNode("bulletList", new[] { new AdfNode("listItem", new[] { cellParagraph }) });
        var richCell = new AdfNode("tableHeader", new[] { cellList });
        richCell.SetAttribute("localId", "retained");
        var table = new AdfNode("table", new[] { new AdfNode("tableRow", new[] { richCell }).SetAttribute("localId", "row") });
        var result = AdfCapture.ToMarkdown(AdfDocuments.Of(new[] { tasks, image, table }));
        Assert.Contains("- [x] Parent", result.Value);
        Assert.Contains("  - [x] Child", result.Value);
        Assert.Contains("![Image](https://example.test/image.png)", result.Value);
        Assert.Contains("Inside table", result.Value);
        Assert.Contains(result.Report.Diagnostics, issue => issue.Code == "ADF_TABLE_CELL_BLOCKS_FLATTENED");
        Assert.Contains(result.Report.NativeDiagnostics, issue => issue.Code == "ADF_NODE_PROPERTIES_DROPPED" && issue.Path == "$.content[2].content[0]");
    }

    [Fact]
    public void TaskIdentityIsDeterministicAndCallerCanSupplyIdentityPolicy() {
        const string markdown = "- [ ] First\n- [x] Second";
        Assert.Equal(AdfCapture.FromMarkdown(markdown).Value.ToJson(), AdfCapture.FromMarkdown(markdown).Value.ToJson());
        var options = new MarkdownAdfExportOptions { LocalIdFactory = path => "custom:" + path };
        AdfDocument document = AdfCapture.FromMarkdown(markdown, options).Value;
        Assert.Equal("custom:$.blocks[0]", document.Content.Single().GetStringAttribute("localId"));
        Assert.Equal(3, document.Content.Single().Content.Select(node => node.GetStringAttribute("localId")).Append(document.Content.Single().GetStringAttribute("localId")).Distinct().Count());
        options.LocalIdFactory = _ => "duplicate";
        Assert.Throws<InvalidOperationException>(() => MarkdownDocument.Parse(markdown).ToAdf(options));
        Assert.True(document.Validate(new AdfValidationOptions { Profile = AdfValidationProfile.FullSchema }).IsValid);
    }

    [Fact]
    public void CallerResolverProjectsExtensionWithoutChangingNativePayload() {
        var node = new AdfNode("extension").SetAttribute("extensionType", "application.test").SetAttribute("extensionKey", "widget").SetAttribute("parameters", new { value = 42 });
        var document = AdfDocuments.Of(new[] { node });
        string native = document.ToJson();
        var options = new AdfMarkdownExportOptions { ExtensionResolver = source => source.GetStringAttribute("extensionKey") == "widget" ? MarkdownDocument.Parse("Resolved widget") : null };
        var result = AdfCapture.ToMarkdown(document, options);
        Assert.Contains("Resolved widget", result.Value);
        Assert.Contains(result.Report.Diagnostics, issue => issue.Code == "ADF_EXTENSION_RESOLVED");
        Assert.Equal(native, document.ToJson());
    }

    [Fact]
    public void ExtensionResolverHandlesInlineExtensionsAndOnlyReceivesExtensionNodes() {
        var inline = new AdfNode("inlineExtension").SetAttribute("extensionKey", "inline");
        var paragraph = new AdfNode("paragraph", new[] { AdfNode.TextNode("Before "), inline, AdfNode.TextNode(" after") });
        var document = AdfDocuments.Of(new[] { paragraph, new AdfNode("vendorFuture") });
        int calls = 0;
        var options = new AdfMarkdownExportOptions { ExtensionResolver = node => { calls++; return MarkdownDocument.Parse("*Resolved*"); } };
        var result = AdfCapture.ToMarkdown(document, options);
        Assert.Contains("Before *Resolved* after", result.Value);
        Assert.Equal(1, calls);
        Assert.Contains(result.Report.NativeDiagnostics, issue => issue.Code == "ADF_EXTENSION_RESOLVED" && issue.Path == "$.content[0].content[1]");
        options.ExtensionResolver = _ => MarkdownDocument.Parse("# Block");
        Assert.Throws<InvalidOperationException>(() => document.ToMarkdown(options));
    }
}
