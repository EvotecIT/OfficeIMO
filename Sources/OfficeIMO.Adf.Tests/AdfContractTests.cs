using System.Text.Json;
using OfficeIMO.Adf;
using OfficeIMO.Markdown;
using Xunit;

namespace OfficeIMO.Adf.Tests;

public sealed class AdfContractTests {
    [Fact]
    public void ParsedSparseModel_CollectionsRemainMutable() {
        AdfDocument document = AdfDocument.Parse("{\"version\":1,\"type\":\"doc\",\"content\":[]}");

        document.SetExtensionData("vendorRoot", JsonSerializer.SerializeToElement(true));
        var paragraph = new AdfNode("paragraph");
        paragraph.SetAttribute("localId", JsonSerializer.SerializeToElement("paragraph-1"));
        paragraph.SetExtensionData("vendorNode", JsonSerializer.SerializeToElement(17));
        paragraph.AddContent(AdfNode.TextNode("Ready"));
        document.AddContent(paragraph);

        using JsonDocument output = JsonDocument.Parse(document.ToJson());
        Assert.True(output.RootElement.GetProperty("vendorRoot").GetBoolean());
        JsonElement writtenParagraph = output.RootElement.GetProperty("content")[0];
        Assert.Equal("paragraph-1", writtenParagraph.GetProperty("attrs").GetProperty("localId").GetString());
        Assert.Equal(17, writtenParagraph.GetProperty("vendorNode").GetInt32());
        Assert.Equal("Ready", writtenParagraph.GetProperty("content")[0].GetProperty("text").GetString());
    }

    [Fact]
    public void SetAttribute_PreservesCustomJsonValuesOnDynamicRuntimes() {
        var node = new AdfNode("extension").SetAttribute("parameters", new {
            html = "<strong>Ready</strong>",
            enabled = true,
            levels = new[] { 1, 2 }
        });

        JsonElement parameters = node.Attributes["parameters"];
        Assert.Equal("<strong>Ready</strong>", parameters.GetProperty("html").GetString());
        Assert.True(parameters.GetProperty("enabled").GetBoolean());
        Assert.Equal(2, parameters.GetProperty("levels").GetArrayLength());
    }

    [Fact]
    public void SetAttribute_PreservesReadOnlyDictionariesAsJsonObjects() {
        var values = new ObjectReadOnlyDictionary(new Dictionary<string, object?> {
            ["html"] = "<strong>Ready</strong>",
            ["enabled"] = true,
            ["levels"] = new[] { 1, 2 }
        });

        var node = new AdfNode("extension").SetAttribute("parameters", values);

        JsonElement parameters = node.Attributes["parameters"];
        Assert.Equal(JsonValueKind.Object, parameters.ValueKind);
        Assert.Equal("<strong>Ready</strong>", parameters.GetProperty("html").GetString());
        Assert.True(parameters.GetProperty("enabled").GetBoolean());
        Assert.Equal(2, parameters.GetProperty("levels").GetArrayLength());
    }

    [Fact]
    public void ParseWrite_PreservesUnknownNodesMarksAttributesAndProperties() {
        const string json = "{\"version\":1,\"type\":\"doc\",\"vendorRoot\":{\"enabled\":true},\"content\":[{\"type\":\"vendorPanel\",\"attrs\":{\"tone\":\"blue\"},\"vendorNode\":17,\"content\":[{\"type\":\"text\",\"text\":\"Hello\",\"marks\":[{\"type\":\"vendorMark\",\"attrs\":{\"x\":1},\"vendorMarkProperty\":\"kept\"}]}]}]}";

        AdfDocument document = AdfDocument.Parse(json);
        string output = document.ToJson();

        using JsonDocument parsed = JsonDocument.Parse(output);
        JsonElement root = parsed.RootElement;
        Assert.True(root.GetProperty("vendorRoot").GetProperty("enabled").GetBoolean());
        JsonElement node = root.GetProperty("content")[0];
        Assert.Equal("vendorPanel", node.GetProperty("type").GetString());
        Assert.Equal(17, node.GetProperty("vendorNode").GetInt32());
        Assert.Equal("blue", node.GetProperty("attrs").GetProperty("tone").GetString());
        Assert.Equal("kept", node.GetProperty("content")[0].GetProperty("marks")[0].GetProperty("vendorMarkProperty").GetString());
    }

    [Fact]
    public void Parse_DuplicateKnownPropertiesUseTheLastValue() {
        const string json = "{\"version\":1,\"type\":\"doc\",\"content\":[{" +
            "\"type\":17,\"type\":\"paragraph\"," +
            "\"attrs\":[],\"attrs\":{\"source\":\"last\"}," +
            "\"content\":{},\"content\":[{" +
                "\"type\":false,\"type\":\"text\"," +
                "\"text\":17,\"text\":\"Last text\"," +
                "\"marks\":{},\"marks\":[{" +
                    "\"type\":null,\"type\":\"link\"," +
                    "\"attrs\":[],\"attrs\":{\"href\":\"https://example.com/last\"}" +
                "}]" +
            "}]," +
            "\"marks\":{},\"marks\":[{\"type\":\"strong\"}]" +
        "}]}";

        AdfDocument document = AdfDocument.Parse(json);

        AdfNode paragraph = Assert.Single(document.Content);
        Assert.Equal("paragraph", paragraph.Type);
        Assert.Equal("last", paragraph.GetStringAttribute("source"));
        Assert.Equal("strong", Assert.Single(paragraph.Marks).Type);
        AdfNode text = Assert.Single(paragraph.Content);
        Assert.Equal("Last text", text.Text);
        AdfMark link = Assert.Single(text.Marks);
        Assert.Equal("link", link.Type);
        Assert.Equal("https://example.com/last", link.Attributes["href"].GetString());
    }

    [Theory]
    [InlineData(3)]
    [InlineData(20)]
    public void ParsedAttributes_KeepSourceOrderAndLastValuesThroughEdits(int count) {
        string source = string.Join(",", Enumerable.Range(0, count).Select(i => $"\"a{i}\":{i}"));
        AdfDocument document = AdfDocument.Parse(
            $"{{\"version\":1,\"type\":\"doc\",\"content\":[{{\"type\":\"rule\",\"attrs\":{{{source},\"a1\":[\"last\"]}}}}]}}");
        AdfNode node = Assert.Single(document.Content);
        IReadOnlyDictionary<string, JsonElement> attributes = node.Attributes;

        Assert.Equal(Enumerable.Range(0, count).Select(i => "a" + i), attributes.Keys);
        Assert.Equal("last", attributes["a1"][0].GetString());
        Assert.Equal(count - 1, node.GetInt32Attribute("a" + (count - 1)));

        Assert.True(node.RemoveAttribute("a0"));
        node.SetAttribute("a1", "changed");
        node.SetAttribute("added", true);

        Assert.False(attributes.ContainsKey("a0"));
        Assert.Equal("changed", attributes["a1"].GetString());
        Assert.Equal(count, AdfDocument.Parse(document.ToJson()).Content[0].Attributes.Count);
    }

    [Fact]
    public void Parse_ReportsMalformedJsonBeforeAnEarlierShapeError() {
        const string wrongShape = "{\"version\":1,\"type\":\"doc\",\"content\":[{\"type\":5},{\"type\":\"rule\"}]";

        Assert.ThrowsAny<JsonException>(() => AdfDocument.Parse(wrongShape));
        FormatException error = Assert.Throws<FormatException>(() => AdfDocument.Parse(wrongShape + "}"));
        Assert.Equal("$.content[0].type must be a non-empty string.", error.Message);
    }

    [Fact]
    public void MarkdownRoundTrip_PreservesCommonDocumentStructure() {
        const string markdown = "# Status\n\nThis is **ready** with [details](https://example.com).\n\n- First\n- Second\n\n```powershell\nGet-Date\n```";

        AdfConverted<AdfDocument> adf = AdfCapture.FromMarkdown(markdown);
        AdfConverted<string> roundTrip = AdfCapture.ToMarkdown(adf.Value);

        Assert.Contains("# Status", roundTrip.Value);
        Assert.Contains("**ready**", roundTrip.Value);
        Assert.Contains("[details](https://example.com)", roundTrip.Value);
        Assert.Contains("- First", roundTrip.Value);
        Assert.Contains("```powershell", roundTrip.Value);
        Assert.False(adf.Report.HasErrors);
    }

    [Fact]
    public void MarkdownProjection_ReportsExplicitEmptyParagraphLoss() {
        var document = AdfDocuments.Of(new[] { new AdfNode("paragraph") });

        AdfConverted<string> result = AdfCapture.ToMarkdown(document);

        Assert.Empty(result.Value);
        Assert.False(result.Report.IsLossless);
        AdfConversionDiagnostic diagnostic = Assert.Single(result.Report.NativeDiagnostics, item => item.Code == "ADF_EMPTY_PARAGRAPH_DROPPED");
        Assert.Equal("$.content[0]", diagnostic.Path);
    }

    [Fact]
    public void HeadingProjection_ReportsDroppedProperties() {
        var heading = new AdfNode("heading", new[] { AdfNode.TextNode("Status") });
        heading.SetAttribute("level", 2).SetAttribute("localId", "heading-1");
        heading.SetExtensionData("vendorHeadingOption", JsonSerializer.SerializeToElement(true));
        var document = AdfDocuments.Of(new[] { heading });

        AdfConverted<string> result = AdfCapture.ToMarkdown(document);

        Assert.False(result.Report.IsLossless);
        AdfConversionDiagnostic diagnostic = Assert.Single(result.Report.NativeDiagnostics, item => item.Code == "ADF_HEADING_PROPERTIES_DROPPED");
        Assert.Equal("$.content[0]", diagnostic.Path);
    }

    [Fact]
    public void HtmlConversion_UsesOfficeimoPipelines() {
        AdfConverted<AdfDocument> adf = AdfCapture.FromHtml("<h2>Report</h2><p><strong>Ready</strong></p>");
        AdfConverted<string> html = AdfCapture.ToHtml(adf.Value);

        Assert.Contains("<h2", html.Value);
        Assert.Contains("Report", html.Value);
        Assert.Contains("<strong>Ready</strong>", html.Value);
        Assert.Contains(adf.Report.Diagnostics, item => item.Code == "ADF_HTML_VIA_MARKDOWN");
        Assert.Contains(html.Report.Diagnostics, item => item.Code == "ADF_TO_HTML_VIA_MARKDOWN");
    }

    [Fact]
    public void Validation_WarnsForUnknownNodesWithoutRejectingRoundTrip() {
        AdfDocument document = AdfDocument.Parse("{\"version\":1,\"type\":\"doc\",\"content\":[{\"type\":\"futureNode\",\"attrs\":{\"a\":1}}]}");

        AdfValidationResult result = document.Validate();

        Assert.True(result.IsValid);
        Assert.Contains(result.Issues, item => item.Code == "ADF_UNKNOWN_NODE");
    }

    [Theory]
    [InlineData("{\"type\":\"file\",\"collection\":\"files\"}", "ADF_MEDIA_ID")]
    [InlineData("{\"type\":\"file\",\"id\":17,\"collection\":\"files\"}", "ADF_MEDIA_ID")]
    [InlineData("{\"type\":\"link\",\"id\":\"media-1\"}", "ADF_MEDIA_COLLECTION")]
    [InlineData("{\"type\":\"link\",\"id\":\"media-1\",\"collection\":42}", "ADF_MEDIA_COLLECTION")]
    [InlineData("{\"type\":\"external\"}", "ADF_MEDIA_URL")]
    [InlineData("{\"type\":\"external\",\"url\":42}", "ADF_MEDIA_URL")]
    [InlineData("{\"type\":\"unknown\"}", "ADF_MEDIA_TYPE")]
    [InlineData("{\"type\":42}", "ADF_MEDIA_TYPE")]
    public void Validation_RequiresSchemaDefinedMediaSourceAttributes(string attributesJson, string expectedCode) {
        AdfDocument document = AdfDocument.Parse(
            "{\"version\":1,\"type\":\"doc\",\"content\":[{\"type\":\"mediaSingle\",\"content\":[{\"type\":\"media\",\"attrs\":" + attributesJson + "}]}]}");

        AdfValidationResult result = document.Validate();

        Assert.False(result.IsValid);
        AdfValidationIssue issue = Assert.Single(result.Issues, item => item.Code == expectedCode);
        Assert.StartsWith("$.content[0].content[0].attrs.", issue.Path);
    }

    [Theory]
    [InlineData("{\"type\":\"file\",\"id\":\"media-1\",\"collection\":\"files\"}")]
    [InlineData("{\"type\":\"link\",\"id\":\"media-1\",\"collection\":\"\"}")]
    [InlineData("{\"type\":\"external\",\"url\":\"\"}")]
    public void Validation_AcceptsSchemaDefinedMediaSourceAttributes(string attributesJson) {
        AdfDocument document = AdfDocument.Parse(
            "{\"version\":1,\"type\":\"doc\",\"content\":[{\"type\":\"mediaSingle\",\"content\":[{\"type\":\"media\",\"attrs\":" + attributesJson + "}]}]}");

        Assert.True(document.Validate().IsValid);
    }

    [Theory]
    [InlineData("text")]
    [InlineData("hardBreak")]
    [InlineData("mention")]
    [InlineData("tableCell")]
    public void Validation_RejectsKnownNonBlockNodesAtDocumentRoot(string nodeType) {
        var document = AdfDocument.Create();
        document.AddContent(nodeType == "text" ? AdfNode.TextNode("invalid") : new AdfNode(nodeType));

        AdfValidationResult result = document.Validate();

        Assert.False(result.IsValid);
        AdfValidationIssue issue = Assert.Single(result.Issues, item => item.Code == "ADF_ROOT_CHILD");
        Assert.Equal("$.content[0]", issue.Path);
    }

    [Fact]
    public void MarkdownTaskList_UsesNativeAdfTaskNodesAndRoundTrips() {
        AdfConverted<AdfDocument> result = AdfCapture.FromMarkdown("- [x] Ready\n- [ ] Pending");

        AdfNode list = Assert.Single(result.Value.Content);
        Assert.Equal("taskList", list.Type);
        Assert.False(string.IsNullOrWhiteSpace(list.GetStringAttribute("localId")));
        Assert.Collection(
            list.Content,
            item => {
                Assert.Equal("taskItem", item.Type);
                Assert.Equal("DONE", item.GetStringAttribute("state"));
                Assert.False(string.IsNullOrWhiteSpace(item.GetStringAttribute("localId")));
                Assert.Equal("Ready", Assert.Single(item.Content).Text);
            },
            item => {
                Assert.Equal("taskItem", item.Type);
                Assert.Equal("TODO", item.GetStringAttribute("state"));
                Assert.False(string.IsNullOrWhiteSpace(item.GetStringAttribute("localId")));
                Assert.Equal("Pending", Assert.Single(item.Content).Text);
            });
        Assert.True(result.Value.Validate().IsValid);
        Assert.DoesNotContain(result.Report.Diagnostics, item => item.Code == "MARKDOWN_TASK_LIST_FALLBACK");

        AdfConverted<string> roundTrip = AdfCapture.ToMarkdown(result.Value);
        Assert.Equal("- [x] Ready\n- [ ] Pending", roundTrip.Value.Replace("\r\n", "\n"));
        Assert.DoesNotContain(roundTrip.Report.Diagnostics, item => item.Code == "ADF_UNSUPPORTED_NODE");
    }

    [Fact]
    public void MarkdownComplexTaskList_UsesVisibleMarkerFallback() {
        var task = ListItem.Task("Ready", done: true);
        task.AddAdditionalParagraph(new InlineSequence().Text("Details"));
        var list = new UnorderedListBlock();
        list.AddItem(task);

        using var addedDocument = MarkdownDocument.Create();
        addedDocument.Add(list);
        AdfConverted<AdfDocument> result = AdfCapture.FromMarkdown(addedDocument);

        Assert.Equal("bulletList", Assert.Single(result.Value.Content).Type);
        Assert.Contains(result.Report.Diagnostics, item => item.Code == "MARKDOWN_TASK_LIST_FALLBACK");
    }

    [Fact]
    public void Validation_RejectsTaskItemUnderBulletList() {
        AdfDocument document = AdfDocument.Parse("{\"version\":1,\"type\":\"doc\",\"content\":[{\"type\":\"bulletList\",\"content\":[{\"type\":\"taskItem\",\"attrs\":{\"state\":\"DONE\"},\"content\":[{\"type\":\"paragraph\",\"content\":[{\"type\":\"text\",\"text\":\"Ready\"}]}]}]}]}");

        AdfValidationResult result = document.Validate();

        Assert.False(result.IsValid);
        Assert.Contains(result.Issues, item => item.Code == "ADF_LIST_CHILD");
        Assert.Contains(result.Issues, item => item.Code == "ADF_TASK_ITEM_PARENT");
    }

    [Fact]
    public void Validation_RejectsKnownNonTextPayloadsAndMarks() {
        var paragraph = new AdfNode("paragraph") { Text = "invalid" };
        paragraph.AddMark(new AdfMark("strong"));
        var document = AdfDocuments.Of(new[] { paragraph });

        AdfValidationResult result = document.Validate();

        Assert.False(result.IsValid);
        Assert.Contains(result.Issues, item => item.Code == "ADF_TEXT_NOT_ALLOWED" && item.Path == "$.content[0].text");
        Assert.Contains(result.Issues, item => item.Code == "ADF_MARKS_NOT_ALLOWED" && item.Path == "$.content[0].marks");
    }

    [Fact]
    public void Validation_RejectsEmptyTextNodes() {
        var document = AdfDocument.Create();
        document.AddContent(new AdfNode("paragraph", new[] { AdfNode.TextNode(string.Empty) }));

        AdfValidationResult result = document.Validate();

        Assert.False(result.IsValid);
        Assert.Contains(result.Issues, item => item.Code == "ADF_TEXT_REQUIRED" && item.Path == "$.content[0].content[0].text");
    }

    [Theory]
    [InlineData("taskList", "{}", "ADF_TASK_LOCAL_ID")]
    [InlineData("taskItem", "{\"state\":\"DONE\"}", "ADF_TASK_LOCAL_ID")]
    [InlineData("taskItem", "{\"localId\":\"item-1\"}", "ADF_TASK_STATE")]
    [InlineData("taskItem", "{\"localId\":\"item-1\",\"state\":\"done\"}", "ADF_TASK_STATE")]
    public void Validation_RequiresTaskIdentityAndState(string nodeType, string attributesJson, string expectedCode) {
        AdfDocument document = AdfDocument.Parse(
            "{\"version\":1,\"type\":\"doc\",\"content\":[{\"type\":\"" + nodeType + "\",\"attrs\":" + attributesJson + "}]}");

        AdfValidationResult result = document.Validate();

        Assert.False(result.IsValid);
        Assert.Contains(result.Issues, item => item.Code == expectedCode);
    }

    [Theory]
    [InlineData("paragraph", "paragraph")]
    [InlineData("table", "paragraph")]
    [InlineData("codeBlock", "hardBreak")]
    [InlineData("mediaGroup", "paragraph")]
    [InlineData("rule", "text")]
    public void Validation_RejectsKnownInvalidParentChildPairs(string parentType, string childType) {
        var parent = new AdfNode(parentType);
        parent.AddContent(childType == "text" ? AdfNode.TextNode("invalid") : new AdfNode(childType));
        var document = AdfDocuments.Of(new[] { parent });

        AdfValidationResult result = document.Validate();

        Assert.False(result.IsValid);
        Assert.Contains(result.Issues, item => item.Code == "ADF_NODE_CHILD" && item.Path == "$.content[0].content[0]");
    }

    [Theory]
    [InlineData("paragraph", "text")]
    [InlineData("heading", "hardBreak")]
    [InlineData("codeBlock", "text")]
    [InlineData("blockquote", "paragraph")]
    [InlineData("bulletList", "listItem")]
    [InlineData("listItem", "paragraph")]
    [InlineData("taskList", "taskItem")]
    [InlineData("taskItem", "text")]
    [InlineData("table", "tableRow")]
    [InlineData("tableRow", "tableCell")]
    [InlineData("tableCell", "paragraph")]
    [InlineData("mediaSingle", "media")]
    [InlineData("mediaGroup", "media")]
    [InlineData("panel", "paragraph")]
    [InlineData("bodiedExtension", "paragraph")]
    public void Validation_AcceptsKnownParentChildPairs(string parentType, string childType) {
        var parent = new AdfNode(parentType);
        parent.AddContent(childType == "text" ? AdfNode.TextNode("valid") : new AdfNode(childType));
        var document = AdfDocuments.Of(new[] { parent });

        AdfValidationResult result = document.Validate();

        Assert.DoesNotContain(result.Issues, item => item.Code == "ADF_NODE_CHILD" && item.Path == "$.content[0].content[0]");
        Assert.DoesNotContain(result.Issues, item => item.Code == "ADF_LIST_CHILD" && item.Path == "$.content[0].content[0]");
        Assert.DoesNotContain(result.Issues, item => item.Code == "ADF_TASK_LIST_CHILD" && item.Path == "$.content[0].content[0]");
    }

    [Theory]
    [InlineData(false, null)]
    [InlineData(true, null)]
    [InlineData(false, "")]
    [InlineData(false, " ")]
    public void Validation_RequiresNonEmptyStringHrefOnLinkMarks(bool addNonStringHref, string? href) {
        var link = new AdfMark("link");
        if (addNonStringHref) link.SetAttribute("href", 42);
        else if (href != null) link.SetAttribute("href", href);
        var document = AdfDocument.Create();
        document.AddContent(new AdfNode("paragraph", new[] { AdfNode.TextNode("broken", new[] { link }) }));

        AdfValidationResult result = document.Validate();

        Assert.False(result.IsValid);
        AdfValidationIssue issue = Assert.Single(result.Issues, item => item.Code == "ADF_LINK_HREF_REQUIRED");
        Assert.Equal("$.content[0].content[0].marks[0].attrs.href", issue.Path);
    }

    [Theory]
    [InlineData("{}", false)]
    [InlineData("{\"level\":0}", false)]
    [InlineData("{\"level\":1}", true)]
    [InlineData("{\"level\":6}", true)]
    [InlineData("{\"level\":7}", false)]
    [InlineData("{\"level\":\"2\"}", false)]
    [InlineData("{\"level\":1.5}", false)]
    public void Validation_RequiresIntegerHeadingLevelFromOneThroughSix(string attributesJson, bool expectedValid) {
        AdfDocument document = AdfDocument.Parse(
            "{\"version\":1,\"type\":\"doc\",\"content\":[{\"type\":\"heading\",\"attrs\":" + attributesJson + ",\"content\":[{\"type\":\"text\",\"text\":\"Title\"}]}]}");

        AdfValidationResult result = document.Validate();

        Assert.Equal(expectedValid, result.IsValid);
        if (expectedValid) {
            Assert.DoesNotContain(result.Issues, item => item.Code == "ADF_HEADING_LEVEL");
        } else {
            AdfValidationIssue issue = Assert.Single(result.Issues, item => item.Code == "ADF_HEADING_LEVEL");
            Assert.Equal("$.content[0].attrs.level", issue.Path);
        }
    }

    [Fact]
    public void LinkProjection_PreservesTitleAndReportsUnsupportedAttributes() {
        var link = new AdfMark("link")
            .SetAttribute("href", "https://example.com/details")
            .SetAttribute("title", "Ready \"now\"")
            .SetAttribute("collection", "other");
        var document = AdfDocument.Create();
        document.AddContent(new AdfNode("paragraph", new[] { AdfNode.TextNode("details", new[] { link }) }));

        AdfConverted<string> result = AdfCapture.ToMarkdown(document);

        Assert.Contains("[details](https://example.com/details 'Ready \"now\"')", result.Value);
        AdfConversionDiagnostic diagnostic = Assert.Single(
            result.Report.NativeDiagnostics,
            item => item.Code == "ADF_LINK_ATTRIBUTES_DROPPED");
        Assert.Equal(OfficeConversionLossKind.Omission, diagnostic.LossKind);
        Assert.Equal(OfficeConversionLossKind.Omission, Assert.Single(result.Report.Diagnostics).LossKind);
    }

    [Theory]
    [InlineData(OfficeConversionLossKind.None)]
    [InlineData(OfficeConversionLossKind.Approximation)]
    [InlineData(OfficeConversionLossKind.Omission)]
    public void ExplicitErrorDiagnosticCannotBypassStrictLossAcceptance(OfficeConversionLossKind declaredLossKind) {
        var diagnostic = new AdfConversionDiagnostic(
            "ADF_EXPLICIT_FAILURE",
            "$.content[0]",
            "The projection failed.",
            OfficeDiagnosticSeverity.Error,
            declaredLossKind);
        var report = new AdfConversionReport(new[] { diagnostic });

        Assert.Equal(OfficeConversionLossKind.Failure, diagnostic.LossKind);
        Assert.Equal(OfficeConversionLossKind.Failure, Assert.Single(report.Diagnostics).LossKind);
        Assert.True(report.HasErrors);
        Assert.True(report.HasLoss);
        Assert.ThrowsAny<OfficeConversionException>(() => report.ThrowIfLoss());
    }

    [Fact]
    public void LinkProjection_EscapesAndRoundTripsDestinationDelimiters() {
        const string href = "https://example.test/a(b)/docs\\[one]|two";
        var link = new AdfMark("link").SetAttribute("href", href);
        var document = AdfDocument.Create();
        document.AddContent(new AdfNode("paragraph", new[] { AdfNode.TextNode("details", new[] { link }) }));

        AdfConverted<string> markdown = AdfCapture.ToMarkdown(document);
        AdfConverted<AdfDocument> roundTrip = AdfCapture.FromMarkdown(markdown.Document!);

        AdfNode text = Assert.Single(Assert.Single(roundTrip.Value.Content).Content);
        AdfMark roundTripLink = Assert.Single(text.Marks, mark => mark.Type == "link");
        Assert.Equal(href, roundTripLink.GetStringAttribute("href"));
    }

    [Fact]
    public void MarkdownDocumentSoftBreak_StaysTextInsteadOfBecomingHardBreak() {
        var markdown = MarkdownDocument.Create();
        markdown.Add(new ParagraphBlock(new InlineSequence().Text("first").SoftBreak().Text("second")));

        AdfConverted<AdfDocument> adf = AdfCapture.FromMarkdown(markdown);
        AdfConverted<string> roundTrip = AdfCapture.ToMarkdown(adf.Value);

        AdfNode paragraph = Assert.Single(adf.Value.Content);
        Assert.Collection(
            paragraph.Content,
            first => Assert.Equal("first", first.Text),
            newline => Assert.Equal("\n", newline.Text),
            second => Assert.Equal("second", second.Text));
        Assert.True(adf.Value.Validate().IsValid);
        Assert.DoesNotContain(paragraph.Content, node => node.Type == "hardBreak");
        Assert.DoesNotContain(roundTrip.Document!.ToAdf().Content.Single().Content, node => node.Type == "hardBreak");
    }

    [Fact]
    public void CodeBlockProjection_UsesFenceThatCannotCollideWithContent() {
        const string content = "before\n```\n# still code\nafter";
        var document = AdfDocument.Create();
        document.AddContent(new AdfNode("codeBlock", new[] { AdfNode.TextNode(content) }));

        AdfConverted<string> markdown = AdfCapture.ToMarkdown(document);
        AdfConverted<AdfDocument> roundTrip = AdfCapture.FromMarkdown(markdown.Document!);

        Assert.StartsWith(MarkdownFence.BuildSafeFence(content), markdown.Value);
        AdfNode codeBlock = Assert.Single(roundTrip.Value.Content);
        Assert.Equal("codeBlock", codeBlock.Type);
        Assert.Equal(content, Assert.Single(codeBlock.Content).Text);
    }

    [Fact]
    public void MarkdownEmptyCodeFence_ProducesValidEmptyAdfCodeBlock() {
        AdfConverted<AdfDocument> adf = AdfCapture.FromMarkdown("```\n```");

        AdfNode codeBlock = Assert.Single(adf.Value.Content);
        Assert.Equal("codeBlock", codeBlock.Type);
        Assert.Empty(codeBlock.Content);
        Assert.True(adf.Value.Validate().IsValid);

        AdfConverted<string> roundTrip = AdfCapture.ToMarkdown(adf.Value);
        Assert.Equal("```\n```", roundTrip.Value.Replace("\r\n", "\n"));
    }

    [Fact]
    public void CodeBlockProjection_NormalizesExternalLanguageToOneSafeToken() {
        const string content = "Get-Date";
        var document = AdfDocument.Create();
        document.AddContent(new AdfNode("codeBlock", new[] { AdfNode.TextNode(content) }).SetAttribute("language", "powershell\n```\n# Heading"));

        AdfConverted<string> markdown = AdfCapture.ToMarkdown(document);
        AdfConverted<AdfDocument> roundTrip = AdfCapture.FromMarkdown(markdown.Document!);

        Assert.StartsWith("```powershell\n", markdown.Value.Replace("\r\n", "\n"));
        Assert.Contains(markdown.Report.Diagnostics, item => item.Code == "ADF_CODE_LANGUAGE_NORMALIZED");
        AdfNode codeBlock = Assert.Single(roundTrip.Value.Content);
        Assert.Equal("codeBlock", codeBlock.Type);
        Assert.Equal("powershell", codeBlock.GetStringAttribute("language"));
        Assert.Equal(content, Assert.Single(codeBlock.Content).Text);
    }

    [Fact]
    public void CodeBlockProjection_PreventsLanguageFromExtendingTildeFence() {
        const string content = "````\n~";
        var document = AdfDocument.Create();
        document.AddContent(new AdfNode("codeBlock", new[] { AdfNode.TextNode(content) }).SetAttribute("language", "~~~"));
        document.AddContent(new AdfNode("paragraph", new[] { AdfNode.TextNode("After") }));

        AdfConverted<string> markdown = AdfCapture.ToMarkdown(document);
        AdfConverted<AdfDocument> roundTrip = AdfCapture.FromMarkdown(markdown.Document!);

        Assert.StartsWith("~~~\n", markdown.Value.Replace("\r\n", "\n"));
        Assert.Contains(markdown.Report.Diagnostics, item => item.Code == "ADF_CODE_LANGUAGE_NORMALIZED");
        Assert.Collection(
            roundTrip.Value.Content,
            codeBlock => Assert.Equal(content, Assert.Single(codeBlock.Content).Text),
            paragraph => Assert.Equal("After", Assert.Single(paragraph.Content).Text));
    }

    [Fact]
    public void CodeBlockProjection_ReportsDroppedAttributesAndExtensionProperties() {
        var codeBlock = new AdfNode("codeBlock", new[] { AdfNode.TextNode("Get-Date") });
        codeBlock.SetAttribute("uniqueId", "code-1");
        codeBlock.SetExtensionData("vendorCodeOption", JsonSerializer.SerializeToElement(true));
        var document = AdfDocuments.Of(new[] { codeBlock });

        AdfConverted<string> result = AdfCapture.ToMarkdown(document);

        Assert.False(result.Report.IsLossless);
        AdfConversionDiagnostic diagnostic = Assert.Single(result.Report.NativeDiagnostics, item => item.Code == "ADF_CODE_PROPERTIES_DROPPED");
        Assert.Equal("$.content[0]", diagnostic.Path);
    }

    [Fact]
    public void Validation_RejectsMarksInsideCodeBlockText() {
        var codeBlock = new AdfNode("codeBlock", new[] { AdfNode.TextNode("Get-Date", new[] { new AdfMark("strong") }) });
        var document = AdfDocuments.Of(new[] { codeBlock });

        AdfValidationResult result = document.Validate();

        Assert.False(result.IsValid);
        AdfValidationIssue issue = Assert.Single(result.Issues, item => item.Code == "ADF_CODE_MARKS_NOT_ALLOWED");
        Assert.Equal("$.content[0].content[0].marks", issue.Path);
    }

    [Theory]
    [InlineData("first\r\nsecond")]
    [InlineData("first\rsecond")]
    public void CodeBlockProjection_ReportsCarriageReturnLineEndingNormalization(string content) {
        var document = AdfDocument.Create();
        document.AddContent(new AdfNode("codeBlock", new[] { AdfNode.TextNode(content) }));

        AdfConverted<string> markdown = AdfCapture.ToMarkdown(document);
        AdfConverted<AdfDocument> roundTrip = AdfCapture.FromMarkdown(markdown.Document!);

        Assert.False(markdown.Report.IsLossless);
        AdfConversionDiagnostic diagnostic = Assert.Single(markdown.Report.NativeDiagnostics, item => item.Code == "ADF_CODE_LINE_ENDINGS_NORMALIZED");
        Assert.Equal("$.content[0]", diagnostic.Path);
        Assert.Equal("first\nsecond", Assert.Single(Assert.Single(roundTrip.Value.Content).Content).Text);
    }

    [Theory]
    [InlineData("# Heading")]
    [InlineData("> quote")]
    [InlineData("- item")]
    [InlineData("1. item")]
    public void ParagraphProjection_EscapesLineLeadingBlockSyntax(string text) {
        var document = AdfDocument.Create();
        document.AddContent(new AdfNode("paragraph", new[] { AdfNode.TextNode(text) }));

        AdfConverted<string> markdown = AdfCapture.ToMarkdown(document);
        AdfConverted<AdfDocument> roundTrip = AdfCapture.FromMarkdown(markdown.Document!);

        AdfNode paragraph = Assert.Single(roundTrip.Value.Content);
        Assert.Equal("paragraph", paragraph.Type);
        Assert.Equal(text, string.Concat(paragraph.Content.Select(node => node.Text)));
    }

    [Fact]
    public void ParagraphProjection_PreservesLiteralHtmlLikeAndEntityLikeText() {
        const string content = "before <u>value</u> &copy; after";
        var document = AdfDocument.Create();
        document.AddContent(new AdfNode("paragraph", new[] { AdfNode.TextNode(content) }));

        AdfConverted<string> markdown = AdfCapture.ToMarkdown(document);
        AdfConverted<AdfDocument> roundTrip = AdfCapture.FromMarkdown(markdown.Document!);

        AdfNode paragraph = Assert.Single(roundTrip.Value.Content);
        Assert.Equal("paragraph", paragraph.Type);
        Assert.Equal(content, string.Concat(paragraph.Content.Select(node => node.Text)));
    }

    [Fact]
    public void ParagraphProjection_PreservesTerminalHardBreak() {
        var document = AdfDocument.Create();
        document.AddContent(new AdfNode("paragraph", new[] { AdfNode.TextNode("ready"), new AdfNode("hardBreak") }));

        AdfConverted<string> markdown = AdfCapture.ToMarkdown(document);
        AdfConverted<AdfDocument> roundTrip = AdfCapture.FromMarkdown(markdown.Document!);

        AdfNode paragraph = Assert.Single(roundTrip.Value.Content);
        Assert.Collection(
            paragraph.Content,
            text => Assert.Equal("ready", text.Text),
            hardBreak => Assert.Equal("hardBreak", hardBreak.Type));
    }

    [Fact]
    public void HeadingProjection_ReportsMultilineTextAsLossy() {
        var document = AdfDocument.Create();
        document.AddContent(new AdfNode("heading", new[] { AdfNode.TextNode("first\nsecond") }).SetAttribute("level", 2));

        AdfConverted<string> result = AdfCapture.ToMarkdown(document);

        Assert.False(result.Report.IsLossless);
        AdfConversionDiagnostic diagnostic = Assert.Single(result.Report.NativeDiagnostics, item => item.Code == "ADF_HEADING_LINE_BREAK_NORMALIZED");
        Assert.Equal("$.content[0].content[0]", diagnostic.Path);
    }

    [Fact]
    public void TableProjection_PreservesLiteralPipesAndHardBreaks() {
        var document = AdfDocument.Create();
        document.AddContent(new AdfNode("table", new[] {
                new AdfNode("tableRow", new[] {
                        new AdfNode("tableHeader", new[] { new AdfNode("paragraph", new[] { AdfNode.TextNode("Header") }) }),
                        new AdfNode("tableHeader", new[] { new AdfNode("paragraph", new[] { AdfNode.TextNode("Other") }) })
                    }),
                new AdfNode("tableRow", new[] {
                        new AdfNode("tableCell", new[] {
                                new AdfNode("paragraph", new[] {
                                        AdfNode.TextNode("left|right"),
                                        new AdfNode("hardBreak"),
                                        AdfNode.TextNode("next")
                                    })
                            }),
                        new AdfNode("tableCell", new[] { new AdfNode("paragraph", new[] { AdfNode.TextNode("stable") }) })
                    })
            }));

        AdfConverted<string> markdown = AdfCapture.ToMarkdown(document);
        AdfConverted<AdfDocument> roundTrip = AdfCapture.FromMarkdown(markdown.Document!);

        AdfNode table = Assert.Single(roundTrip.Value.Content);
        Assert.Equal(2, table.Content.Count);
        Assert.All(table.Content, row => Assert.Equal(2, row.Content.Count));
        AdfNode paragraph = Assert.Single(table.Content[1].Content[0].Content);
        Assert.Collection(
            paragraph.Content,
            text => Assert.Equal("left", text.Text),
            pipe => Assert.Equal("|", pipe.Text),
            text => Assert.Equal("right", text.Text),
            hardBreak => Assert.Equal("hardBreak", hardBreak.Type),
            text => Assert.Equal("next", text.Text));
    }

    [Fact]
    public void MergedTableCells_SurviveMarkdownAndAdf() {
        // The first header row of the Markdown model stands alone.
        const string html = "<table><thead><tr><th rowspan='2'>Region</th><th colspan='2'>Units</th><th>All</th></tr><tr><th>2025</th><th>2026</th><th></th></tr></thead>" +
            "<tbody><tr><td rowspan='2'>North</td><td>1</td><td>2</td><td rowspan='3'>9</td></tr><tr><td>3</td><td>4</td></tr><tr><td colspan='3'>Total</td></tr></tbody></table>";
        MarkdownDocument source = OfficeIMO.Markdown.Html.HtmlMarkdownConverterExtensions.ToMarkdown(OfficeIMO.Html.HtmlConversionDocument.Parse(html));

        AdfConverted<AdfDocument> adf = AdfCapture.FromMarkdown(source);

        Assert.True(adf.Report.IsLossless);
        Assert.True(adf.Value.Validate().IsValid);
        AdfNode table = Assert.Single(adf.Value.Content);
        Assert.Equal(new[] {
            "tableHeader 1x1 Region, tableHeader 2x1 Units, tableHeader 1x1 All",
            "tableHeader 1x1 , tableHeader 1x1 2025, tableHeader 1x1 2026, tableHeader 1x1 ",
            "tableCell 1x2 North, tableCell 1x1 1, tableCell 1x1 2, tableCell 1x3 9",
            "tableCell 1x1 3, tableCell 1x1 4",
            "tableCell 3x1 Total"
        }, table.Content.Select(row => string.Join(", ", row.Content.Select(cell => cell.Type + " " +
            (cell.GetInt32Attribute("colspan") ?? 1) + "x" + (cell.GetInt32Attribute("rowspan") ?? 1) + " " +
            string.Concat(cell.Content[0].Content.Select(text => text.Text))))));

        AdfConverted<string> back = AdfCapture.ToMarkdown(adf.Value);
        Assert.Empty(back.Report.Diagnostics.Select(static finding => finding.Code));
        Assert.Equal(source.ToMarkdown().Trim(), back.Value);
        Assert.Equal(((IMarkdownBlock)source.Blocks[0]).RenderHtml(), ((IMarkdownBlock)back.Document!.Blocks[0]).RenderHtml());
        Assert.Contains("<td rowspan=\"3\">9</td>", AdfCapture.ToHtml(adf.Value).Value, StringComparison.Ordinal);
    }

    [Fact]
    public void MergedTableCells_AreReportedWhereMarkdownCannotHoldThem() {
        static AdfNode Row(params AdfNode[] cells) => new AdfNode("tableRow", cells);
        AdfNode header = TableCell("tableHeader", "A").SetAttribute("rowspan", 2);
        AdfNode table = new AdfNode("table", new[] { Row(header, TableCell("tableHeader", "B")), Row(TableCell("tableCell", "C")) });
        var document = AdfDocument.Create();
        document.AddContent(table);

        AdfConverted<string> result = AdfCapture.ToMarkdown(document);

        // The header cell ends with the header, and the cell below keeps its column.
        Assert.Equal("| A | B |\n| --- | --- |\n|  | C |", result.Value.Replace("\r\n", "\n"));
        Assert.Equal("$.content[0].content[0].content[0]",
            Assert.Single(result.Report.NativeDiagnostics, item => item.Code == "ADF_TABLE_CELL_ATTRIBUTES_DROPPED").Path);
    }

    [Fact]
    public void MergedTableCells_AreRestoredInTheirOwnTableOnly() {
        static AdfNode Row(params AdfNode[] cells) => new AdfNode("tableRow", cells);
        static AdfNode Merged(string text) => new AdfNode("table", new[] {
            Row(TableCell("tableHeader", text).SetAttribute("colspan", 2)), Row(TableCell("tableCell", "1"), TableCell("tableCell", "2")) });
        var document = AdfDocument.Create();
        document.AddContent(new AdfNode("table", new[] { Row(TableCell("tableHeader", "Outer")), Row(new AdfNode("tableCell", new[] { Merged("Nested") })) }));
        document.AddContent(new AdfNode("extension"));
        document.AddContent(Merged("Last"));

        AdfConverted<MarkdownDocument> result = AdfCapture.ToMarkdownDocument(document, new AdfMarkdownExportOptions {
            ExtensionResolver = static _ => MarkdownDocument.Parse("| X | Y |\n| --- | --- |\n| 1 | 2 |\n")
        });

        TableBlock[] tables = result.Value.DescendantsOfType<TableBlock>().ToArray();
        Assert.Equal(new[] { "Outer", "X,Y", "Last" }, tables.Select(static table => string.Join(",", table.Headers)));
        Assert.Equal(2, Assert.Single(tables[2].HeaderCells, static cell => cell.ColumnSpan > 1).ColumnSpan);
        Assert.Contains("$.content[0]", Assert.Single(result.Report.NativeDiagnostics, static item => item.Code == "ADF_TABLE_MERGED_CELLS_FLATTENED").Path, StringComparison.Ordinal);
    }

    [Fact]
    public void MergedTableCells_AreNotMovedToAnEarlierTableWithTheSameText() {
        static AdfNode Row(params AdfNode[] cells) => new AdfNode("tableRow", cells);
        static AdfNode Body() => Row(TableCell("tableCell", "1"), TableCell("tableCell", "2"));
        var document = AdfDocument.Create();
        document.AddContent(new AdfNode("table", new[] { Row(TableCell("tableHeader", "A"), new AdfNode("tableHeader", new[] { new AdfNode("paragraph") })), Body() }));
        document.AddContent(new AdfNode("extension"));
        document.AddContent(new AdfNode("table", new[] { Row(TableCell("tableHeader", "A").SetAttribute("colspan", 2)), Body() }));

        AdfConverted<MarkdownDocument> result = AdfCapture.ToMarkdownDocument(document, new AdfMarkdownExportOptions {
            ExtensionResolver = static _ => MarkdownDocument.Parse("| A | |\n| --- | --- |\n| 1 | 2 |\n")
        });

        Assert.Equal(new[] { 1, 1, 2 }, result.Value.DescendantsOfType<TableBlock>().Select(static table => table.HeaderCells[0].ColumnSpan));
    }

    [Theory]
    [InlineData(4095, 0)]
    [InlineData(4096, 1)]
    public void CellsBesideAVeryWideMergedCellAreKept(int columnSpan, int flattened) {
        var document = AdfDocument.Create();
        document.AddContent(new AdfNode("table", new[] {
            new AdfNode("tableRow", new[] { TableCell("tableHeader", "A").SetAttribute("colspan", columnSpan), TableCell("tableHeader", "Beside") }),
            new AdfNode("tableRow", new[] { TableCell("tableCell", "1") }) }));

        AdfConverted<MarkdownDocument> result = AdfCapture.ToMarkdownDocument(document);

        Assert.Contains("Beside", result.Value.ToMarkdown(), StringComparison.Ordinal);
        Assert.Equal(flattened, result.Report.NativeDiagnostics.Count(static item => item.Code == "ADF_TABLE_MERGED_CELLS_FLATTENED"));
    }

    [Fact]
    public void MergedTableCells_ThatReachBelowTheTableAreReported() {
        var document = AdfDocument.Create();
        document.AddContent(new AdfNode("table", new[] {
            new AdfNode("tableRow", new[] { TableCell("tableHeader", "A") }), new AdfNode("tableRow", new[] { TableCell("tableCell", "B").SetAttribute("rowspan", 2) }) }));

        Assert.Contains(AdfCapture.ToMarkdown(document).Report.NativeDiagnostics, static item => item.Code == "ADF_TABLE_CELL_ATTRIBUTES_DROPPED");
    }

    [Fact]
    public void TableProjection_ReportsDroppedCellAttributes() {
        var document = AdfDocument.Create();
        document.AddContent(new AdfNode("table", new[] {
                new AdfNode("tableRow", new[] {
                        new AdfNode("tableHeader", new[] { new AdfNode("paragraph", new[] { AdfNode.TextNode("Header") }) }).SetAttribute("colspan", 2).SetAttribute("colwidth", new[] { 120, 120 })
                    })
            }));

        AdfConverted<string> result = AdfCapture.ToMarkdown(document);

        Assert.False(result.Report.IsLossless);
        AdfConversionDiagnostic diagnostic = Assert.Single(result.Report.NativeDiagnostics, item => item.Code == "ADF_TABLE_CELL_ATTRIBUTES_DROPPED");
        Assert.Equal("$.content[0].content[0].content[0]", diagnostic.Path);
    }

    [Fact]
    public void TableProjection_ReportsDroppedTableAttributesAndProperties() {
        var table = new AdfNode("table").SetAttribute("layout", "wide");
        table.SetExtensionData("vendorTableProperty", JsonSerializer.SerializeToElement(true));
        table.AddContent(new AdfNode("tableRow", new[] { TableCell("tableHeader", "Header") }));
        var document = AdfDocuments.Of(new[] { table });

        AdfConverted<string> result = AdfCapture.ToMarkdown(document);

        Assert.False(result.Report.IsLossless);
        AdfConversionDiagnostic diagnostic = Assert.Single(result.Report.NativeDiagnostics, item => item.Code == "ADF_TABLE_ATTRIBUTES_DROPPED");
        Assert.Equal("$.content[0]", diagnostic.Path);
    }

    private sealed class ObjectReadOnlyDictionary : IReadOnlyDictionary<string, object?> {
        private readonly IReadOnlyDictionary<string, object?> _values;

        public ObjectReadOnlyDictionary(IReadOnlyDictionary<string, object?> values) {
            _values = values;
        }

        public object? this[string key] => _values[key];
        public IEnumerable<string> Keys => _values.Keys;
        public IEnumerable<object?> Values => _values.Values;
        public int Count => _values.Count;
        public bool ContainsKey(string key) => _values.ContainsKey(key);
        public bool TryGetValue(string key, out object? value) => _values.TryGetValue(key, out value);
        public IEnumerator<KeyValuePair<string, object?>> GetEnumerator() => _values.GetEnumerator();
        System.Collections.IEnumerator System.Collections.IEnumerable.GetEnumerator() => GetEnumerator();
    }

    [Fact]
    public void MarkdownProjection_ReportsDroppedRootExtensionProperties() {
        var document = AdfDocument.Create();
        document.SetExtensionData("vendorRoot", JsonSerializer.SerializeToElement(true));
        document.AddContent(new AdfNode("paragraph", new[] { AdfNode.TextNode("Ready") }));

        AdfConverted<string> result = AdfCapture.ToMarkdown(document);

        Assert.False(result.Report.IsLossless);
        AdfConversionDiagnostic diagnostic = Assert.Single(result.Report.NativeDiagnostics, item => item.Code == "ADF_ROOT_PROPERTIES_DROPPED");
        Assert.Equal("$", diagnostic.Path);
    }

    [Fact]
    public void TableProjection_ReportsFlattenedCellBlockStructure() {
        var header = TableCell("tableHeader", "First");
        header.AddContent(new AdfNode("paragraph", new[] { AdfNode.TextNode("Second") }));
        var document = AdfDocument.Create();
        document.AddContent(new AdfNode("table", new[] { new AdfNode("tableRow", new[] { header }) }));

        AdfConverted<string> result = AdfCapture.ToMarkdown(document);

        Assert.False(result.Report.IsLossless);
        AdfConversionDiagnostic diagnostic = Assert.Single(result.Report.NativeDiagnostics, item => item.Code == "ADF_TABLE_CELL_BLOCKS_FLATTENED");
        Assert.Equal("$.content[0].content[0].content[0]", diagnostic.Path);
    }

    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public void TableProjection_ReportsHeaderLayoutsMarkdownCannotRepresent(bool mixedFirstRow) {
        var firstRow = new AdfNode("tableRow");
        firstRow.AddContent(TableCell("tableHeader", "First"));
        firstRow.AddContent(TableCell(mixedFirstRow ? "tableCell" : "tableHeader", "Second"));
        var secondRow = new AdfNode("tableRow");
        secondRow.AddContent(TableCell("tableCell", "Third"));
        secondRow.AddContent(TableCell(mixedFirstRow ? "tableCell" : "tableHeader", "Fourth"));
        var document = AdfDocument.Create();
        document.AddContent(new AdfNode("table", new[] { firstRow, secondRow }));

        AdfConverted<string> result = AdfCapture.ToMarkdown(document);

        Assert.False(result.Report.IsLossless);
        AdfConversionDiagnostic diagnostic = Assert.Single(result.Report.NativeDiagnostics, item => item.Code == "ADF_TABLE_HEADER_LAYOUT_NORMALIZED");
        Assert.Equal("$.content[0]", diagnostic.Path);
    }

    [Fact]
    public void InlineCodeProjection_PreservesBackticksAndCombinedMarksRegardlessOfOrder() {
        const string content = "value`tick";
        foreach (AdfMark[] marks in new[] {
                     new[] { new AdfMark("strong"), new AdfMark("code") },
                     new[] { new AdfMark("code"), new AdfMark("strong") },
                 }) {
            var document = AdfDocument.Create();
            document.AddContent(new AdfNode("paragraph", new[] { AdfNode.TextNode(content, marks) }));

            AdfConverted<string> markdown = AdfCapture.ToMarkdown(document);
            AdfConverted<AdfDocument> roundTrip = AdfCapture.FromMarkdown(markdown.Document!);

            AdfNode text = Assert.Single(Assert.Single(roundTrip.Value.Content).Content);
            Assert.Equal(content, text.Text);
            Assert.Contains(text.Marks, mark => mark.Type == "strong");
            Assert.Contains(text.Marks, mark => mark.Type == "code");
        }
    }

    [Theory]
    [InlineData("strong", "**ready**")]
    [InlineData("em", "*ready*")]
    [InlineData("strike", "~~ready~~")]
    public void DelimiterMarkProjection_MovesBoundaryWhitespaceOutsideMarkup(string markType, string renderedCore) {
        var document = AdfDocument.Create();
        document.AddContent(new AdfNode("paragraph", new[] {
                AdfNode.TextNode("before"),
                AdfNode.TextNode(" ready ", new[] { new AdfMark(markType) }),
                AdfNode.TextNode("after"),
            }));

        AdfConverted<string> markdown = AdfCapture.ToMarkdown(document);
        AdfConverted<AdfDocument> roundTrip = AdfCapture.FromMarkdown(markdown.Document!);

        Assert.Contains(" " + renderedCore + " ", markdown.Value);
        Assert.False(markdown.Report.IsLossless);
        Assert.Contains(markdown.Report.Diagnostics, item => item.Code == "ADF_MARK_BOUNDARY_WHITESPACE_NORMALIZED");
        AdfNode paragraph = Assert.Single(roundTrip.Value.Content);
        Assert.Equal("before ready after", string.Concat(paragraph.Content.Select(item => item.Text)));
        Assert.Contains(paragraph.Content, item => item.Text == "ready" && item.Marks.Any(mark => mark.Type == markType));
    }

    [Fact]
    public void InlineCodeProjection_ReportsMarkdownLineBreakNormalization() {
        const string content = "first\nsecond";
        var document = AdfDocument.Create();
        document.AddContent(new AdfNode("paragraph", new[] { AdfNode.TextNode(content, new[] { new AdfMark("code") }) }));

        AdfConverted<string> markdown = AdfCapture.ToMarkdown(document);
        AdfConverted<AdfDocument> roundTrip = AdfCapture.FromMarkdown(markdown.Document!);

        Assert.Contains(markdown.Report.Diagnostics, item => item.Code == "ADF_CODE_MARK_LINE_BREAK_NORMALIZED");
        AdfNode text = Assert.Single(Assert.Single(roundTrip.Value.Content).Content);
        Assert.Equal("first second", text.Text);
        Assert.Contains(text.Marks, mark => mark.Type == "code");
    }

    [Theory]
    [InlineData("sup", "^2^")]
    [InlineData("sub", "~2~")]
    public void SubsupProjection_RoundTripsThroughMarkdownAndHtml(string script, string expectedMarkdown) {
        var document = AdfDocument.Create();
        document.AddContent(new AdfNode("paragraph", new[] {
                AdfNode.TextNode("2", new[] { new AdfMark("subsup").SetAttribute("type", script) })
            }));

        AdfConverted<string> markdown = AdfCapture.ToMarkdown(document);
        AdfConverted<AdfDocument> roundTrip = AdfCapture.FromMarkdown(markdown.Document!);
        AdfConverted<string> html = AdfCapture.ToHtml(document);

        Assert.Contains(expectedMarkdown, markdown.Value);
        AdfMark mark = Assert.Single(Assert.Single(Assert.Single(roundTrip.Value.Content).Content).Marks);
        Assert.Equal("subsup", mark.Type);
        Assert.Equal(script, mark.GetStringAttribute("type"));
        Assert.Contains(script == "sup" ? "<sup>2</sup>" : "<sub>2</sub>", html.Value);
    }

    [Theory]
    [InlineData("sup", "x^y", "^x\\^y^")]
    [InlineData("sub", "x~y", "~x\\~y~")]
    public void SubsupProjectionEscapesItsOwnDelimiter(string script, string text, string expectedMarkdown) {
        var document = AdfDocument.Create();
        document.AddContent(new AdfNode("paragraph", new[] {
                AdfNode.TextNode(text, new[] { new AdfMark("subsup").SetAttribute("type", script) })
            }));

        AdfConverted<string> markdown = AdfCapture.ToMarkdown(document);
        AdfConverted<AdfDocument> roundTrip = AdfCapture.FromMarkdown(markdown.Document!);

        Assert.Contains(expectedMarkdown, markdown.Value, StringComparison.Ordinal);
        IReadOnlyList<AdfNode> restored = Assert.Single(roundTrip.Value.Content).Content;
        Assert.Equal(text, string.Concat(restored.Select(node => node.Text)));
        Assert.All(restored, node => Assert.Contains(node.Marks,
            mark => mark.Type == "subsup" && mark.GetStringAttribute("type") == script));
    }

    [Theory]
    [InlineData("sup", "before ^ready^ after")]
    [InlineData("sub", "before ~ready~ after")]
    public void SubsupProjectionMovesBoundaryWhitespaceOutsideMarkdownDelimiters(string script, string expectedMarkdown) {
        var document = AdfDocument.Create();
        document.AddContent(new AdfNode("paragraph", new[] {
                AdfNode.TextNode("before"),
                AdfNode.TextNode(" ready ", new[] { new AdfMark("subsup").SetAttribute("type", script) }),
                AdfNode.TextNode("after")
            }));

        AdfConverted<string> markdown = AdfCapture.ToMarkdown(document);
        AdfConverted<AdfDocument> roundTrip = AdfCapture.FromMarkdown(markdown.Document!);

        Assert.Contains(expectedMarkdown, markdown.Value, StringComparison.Ordinal);
        Assert.Contains(markdown.Report.Diagnostics, item => item.Code == "ADF_MARK_BOUNDARY_WHITESPACE_NORMALIZED");
        IReadOnlyList<AdfNode> restored = Assert.Single(roundTrip.Value.Content).Content;
        Assert.Equal("before ready after", string.Concat(restored.Select(node => node.Text)));
        Assert.Contains(restored, node => node.Text == "ready" && node.Marks.Any(mark =>
            mark.Type == "subsup" && mark.GetStringAttribute("type") == script));
    }

    [Fact]
    public void UnderlineProjection_RoundTripsThroughMarkdownAndHtml() {
        var document = AdfDocument.Create();
        document.AddContent(new AdfNode("paragraph", new[] { AdfNode.TextNode("underlined", new[] { new AdfMark("underline") }) }));

        AdfConverted<string> markdown = AdfCapture.ToMarkdown(document);
        AdfConverted<AdfDocument> roundTrip = AdfCapture.FromMarkdown(markdown.Document!);
        AdfConverted<string> html = AdfCapture.ToHtml(document);

        Assert.Contains("<u>underlined</u>", markdown.Value);
        Assert.Contains("<u>underlined</u>", html.Value);
        Assert.Contains(Assert.Single(Assert.Single(roundTrip.Value.Content).Content).Marks,
            mark => mark.Type == "underline");
    }

    private static AdfNode TableCell(string type, string text) => new AdfNode(type, new[] { new AdfNode("paragraph", new[] { AdfNode.TextNode(text) }) });
}
