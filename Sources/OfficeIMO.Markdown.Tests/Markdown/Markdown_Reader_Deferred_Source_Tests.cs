using OfficeIMO.Markdown;
using Xunit;

namespace OfficeIMO.Tests.MarkdownSuite;

public sealed class Markdown_Reader_Deferred_Source_Tests {
    private const string RichMarkdown =
        "# Release notes\n" +
        "\n" +
        "Intro with **strong**, _emphasis_, `code`, a [link](https://example.com \"Title\") and ![logo](logo.png).\\\n" +
        "Escaped \\* star and &amp; entity.\n" +
        "\n" +
        "- [x] done item\n" +
        "  - nested item\n" +
        "\n" +
        "  continuation paragraph\n" +
        "1. ordered\n" +
        "\n" +
        "> quoted *text*\n" +
        "\n" +
        "> [!NOTE] Heads up\n" +
        "> callout body\n" +
        "\n" +
        "| Name | Value |\n" +
        "| :--- | ----: |\n" +
        "| a | `b` |\n" +
        "\n" +
        "```csharp\n" +
        "var x = 1;\n" +
        "```\n" +
        "\n" +
        "Term\n" +
        ": Definition\n" +
        "\n" +
        "Footnote ref[^1].\n" +
        "\n" +
        "[^1]: Footnote body.\n" +
        "\n" +
        "<div>raw html</div>\n" +
        "\n" +
        "***\n";

    public static IEnumerable<object?[]> Profiles() {
        yield return new object?[] { null };
        yield return new object?[] { MarkdownProfile.CommonMark };
        yield return new object?[] { MarkdownProfile.GitHubFlavoredMarkdown };
        yield return new object?[] { MarkdownProfile.Portable };
    }

    [Theory]
    [MemberData(nameof(Profiles))]
    public void Parse_SourceInformation_Matches_SourceBacked_Parse(MarkdownProfile? profile) {
        MarkdownLoadOptions? options = profile.HasValue ? MarkdownLoadOptions.CreateProfile(profile.Value) : null;
        var expected = MarkdownReader.ParseWithSyntaxTree(RichMarkdown, options);

        var document = MarkdownDocument.Parse(RichMarkdown, options);
        string html = document.ToHtml();
        string markdown = document.ToMarkdown();
        var objects = document.Descendants().Prepend(document).ToList();
        var expectedObjects = expected.Document.Descendants().Prepend(expected.Document).ToList();

        Assert.Equal(expectedObjects.Select(item => item.GetType()), objects.Select(item => item.GetType()));
        Assert.Equal(expectedObjects.Select(item => item.SourceSpan), objects.Select(item => item.SourceSpan));
        var parseInfo = Assert.IsType<MarkdownParseInfo>(document.ParseInfo);
        Assert.Same(document, parseInfo.Document);
        Assert.Equal(
            expected.FinalSyntaxTree.DescendantsAndSelf().Select(NodeSignature),
            parseInfo.FinalSyntaxTree.DescendantsAndSelf().Select(NodeSignature));
        for (int i = 0; i < objects.Count; i++) {
            Assert.Equal(
                NodeSignature(expected.FindFinalNodeForAssociatedObject(expectedObjects[i])),
                NodeSignature(parseInfo.FindFinalNodeForAssociatedObject(objects[i])));
        }

        Assert.Equal(expected.Document.ToHtml(), html);
        Assert.Equal(expected.Document.ToMarkdown(), markdown);
        Assert.Equal(html, document.ToHtml());
        Assert.Equal(markdown, document.ToMarkdown());
        MarkdownInvariantAssert.MappedAssociatedObjectsAreConsistent(parseInfo);
    }

    [Fact]
    public void Parse_Typed_SourceSpans_Match_SourceBacked_Parse_When_Read_First() {
        var expected = MarkdownReader.ParseWithSyntaxTree(RichMarkdown).Document;

        var code = MarkdownDocument.Parse(RichMarkdown).DescendantObjectsOfType<CodeBlock>().Single();
        var item = MarkdownDocument.Parse(RichMarkdown).DescendantObjectsOfType<ListItem>().First();
        var link = MarkdownDocument.Parse(RichMarkdown).DescendantObjectsOfType<LinkInline>().Single();
        var heading = MarkdownDocument.Parse(RichMarkdown).DescendantObjectsOfType<HeadingBlock>().Single();

        Assert.Equal(expected.DescendantObjectsOfType<CodeBlock>().Single().ContentSourceSpan, code.ContentSourceSpan);
        Assert.Equal(expected.DescendantObjectsOfType<ListItem>().First().TaskMarkerSourceSpan, item.TaskMarkerSourceSpan);
        Assert.Equal(expected.DescendantObjectsOfType<LinkInline>().Single().UrlSourceSpan, link.UrlSourceSpan);
        Assert.Equal(expected.DescendantObjectsOfType<HeadingBlock>().Single().OpeningMarkerSourceSpan, heading.OpeningMarkerSourceSpan);
        Assert.NotNull(code.ContentSourceSpan);
        Assert.NotNull(link.UrlSourceSpan);
    }

    [Fact]
    public void Parse_SourceInformation_Describes_The_Parsed_Text_After_Edits() {
        var expectedList = MarkdownReader.ParseWithSyntaxTree(RichMarkdown).Document.Blocks.OfType<UnorderedListBlock>().First();
        var list = MarkdownDocument.Parse(RichMarkdown).Blocks.OfType<UnorderedListBlock>().First();
        var removed = list.Items[0];
        var added = new ListItem(new InlineSequence().Text("added"));

        list.RemoveItem(list.Items[0]);
        list.AddItem(added);
        var parseInfo = Assert.IsType<MarkdownParseInfo>(list.Document!.ParseInfo);

        Assert.Equal(expectedList.SourceSpan, list.SourceSpan);
        Assert.Equal(expectedList.Items[0].SourceSpan, removed.SourceSpan);
        Assert.Equal(expectedList.Items[0].MarkerSourceSpan, removed.MarkerSourceSpan);
        Assert.Null(added.SourceSpan);
        Assert.NotNull(parseInfo.FindFinalNodeForAssociatedObject(removed));
        Assert.Null(parseInfo.FindFinalNodeForAssociatedObject(added));
    }

    [Fact]
    public void Parse_Table_Cell_Inlines_Read_Through_The_Table_Match_SourceBacked_Parse() {
        const string markdown =
            "| Name | Notes |\n" +
            "| --- | --- |\n" +
            "| a | - [link](https://example.com) |\n";
        var expected = MarkdownReader.ParseWithSyntaxTree(markdown).Document.Blocks.OfType<TableBlock>().Single();

        var table = MarkdownDocument.Parse(markdown).Blocks.OfType<TableBlock>().Single();
        var link = table.RowInlines[0][1].Nodes.OfType<LinkInline>().Single();
        var expectedLink = expected.RowInlines[0][1].Nodes.OfType<LinkInline>().Single();

        Assert.NotNull(expectedLink.UrlSourceSpan);
        Assert.Equal(expectedLink.UrlSourceSpan, link.UrlSourceSpan);
        Assert.Equal(expectedLink.SourceSpan, link.SourceSpan);
    }

    [Fact]
    public void Parse_Table_Cell_Inlines_Keep_Parsed_Source_After_Edits() {
        const string markdown =
            "| Name | Notes |\n" +
            "| --- | --- |\n" +
            "| a | - [link](https://example.com) |\n";
        var expected = MarkdownReader.ParseWithSyntaxTree(markdown).Document.Blocks.OfType<TableBlock>().Single();
        var expectedLink = expected.RowInlines[0][1].Nodes.OfType<LinkInline>().Single();

        var cell = MarkdownDocument.Parse(markdown).Blocks.OfType<TableBlock>().Single().RowInlines[0][1];
        var parsedLink = cell.Nodes.OfType<LinkInline>().Single();
        var replacement = new LinkInline("other", "https://example.org", title: null);
        cell.ReplaceItems(cell.Nodes.Select(node => ReferenceEquals(node, parsedLink) ? replacement : node).ToList());

        Assert.Equal(expectedLink.UrlSourceSpan, parsedLink.UrlSourceSpan);
        Assert.NotNull(parsedLink.UrlSourceSpan);
        Assert.Null(replacement.UrlSourceSpan);
    }

    [Fact]
    public void Parse_Concurrent_First_Reads_See_Complete_Source_Information() {
        var expected = MarkdownReader.ParseWithSyntaxTree(RichMarkdown).Document;
        var expectedSpans = expected.Descendants().Select(item => item.SourceSpan).ToList();

        for (int attempt = 0; attempt < 20; attempt++) {
            var document = MarkdownDocument.Parse(RichMarkdown);
            var objects = document.Descendants().ToList();
            using var start = new Barrier(4);
            var results = new object?[4];
            var threads = Enumerable.Range(0, 4)
                .Select(worker => new Thread(() => {
                    start.SignalAndWait();
                    results[worker] = worker % 2 == 0
                        ? document.ParseInfo
                        : objects.Select(item => item.SourceSpan).ToList();
                }))
                .ToList();
            threads.ForEach(thread => thread.Start());
            threads.ForEach(thread => thread.Join());

            Assert.All(results.OfType<MarkdownParseInfo>(), info => Assert.Same(document.ParseInfo, info));
            Assert.All(results.OfType<List<MarkdownSourceSpan?>>(), spans => Assert.Equal(expectedSpans, spans));
            Assert.Equal(2, results.OfType<MarkdownParseInfo>().Count());
        }
    }

    [Fact]
    public void Parse_Can_Be_Rendered_While_Other_Threads_Read_The_Document() {
        var expected = MarkdownReader.ParseWithSyntaxTree(RichMarkdown).Document;
        string expectedHtml = expected.ToHtml();
        var expectedSpans = expected.Descendants().Select(item => item.SourceSpan).ToList();

        for (int attempt = 0; attempt < 50; attempt++) {
            var document = MarkdownDocument.Parse(RichMarkdown);
            using var start = new Barrier(4);
            var results = new object?[4];
            var threads = Enumerable.Range(0, 4)
                .Select(worker => new Thread(() => {
                    start.SignalAndWait();
                    results[worker] = worker % 2 == 0
                        ? document.ToHtml()
                        : document.Descendants().Select(item => item.SourceSpan).ToList();
                }))
                .ToList();
            threads.ForEach(thread => thread.Start());
            threads.ForEach(thread => thread.Join());

            Assert.Equal(new[] { expectedHtml, expectedHtml }, results.OfType<string>());
            Assert.Equal(2, results.OfType<List<MarkdownSourceSpan?>>().Count());
            Assert.All(results.OfType<List<MarkdownSourceSpan?>>(), spans => Assert.Equal(expectedSpans, spans));
        }
    }

    [Fact]
    public void Parse_Blocks_And_Source_Of_The_Document_Can_Be_Read_First_At_The_Same_Time() {
        var expected = MarkdownReader.ParseWithSyntaxTree(RichMarkdown).Document;
        var expectedSpans = expected.Descendants().Select(item => item.SourceSpan).ToList();

        for (int attempt = 0; attempt < 300; attempt++) {
            var document = MarkdownDocument.Parse(RichMarkdown);
            using var start = new Barrier(4);
            var failures = new Exception?[4];
            var threads = Enumerable.Range(0, 4)
                .Select(worker => new Thread(() => {
                    start.SignalAndWait();
                    try {
                        if (worker % 2 == 0) {
                            Assert.Equal(expectedSpans, document.Descendants().Select(item => item.SourceSpan).ToList());
                        } else {
                            Assert.Equal(expected.SourceSpan, document.SourceSpan);
                            Assert.NotNull(document.ParseInfo);
                        }
                    } catch (Exception exception) {
                        failures[worker] = exception;
                    }
                }))
                .ToList();
            threads.ForEach(thread => thread.Start());
            threads.ForEach(thread => thread.Join());

            Assert.All(failures, Assert.Null);
        }
    }

    [Theory]
    [InlineData("abcd", "abef")]
    [InlineData("abcdefgh", "abcdefxy")]
    [InlineData("abcde", "abcdf")]
    [InlineData("abcd", "xycd")]
    [InlineData("111684", "164500")]
    public void Table_Cell_Edited_After_It_Was_Read_Shows_The_New_Text(string before, string after) {
        var document = MarkdownDocument.Parse($"| h |\n| --- |\n| {before} |\n");
        var table = Assert.IsType<TableBlock>(Assert.Single(document.Blocks));
        Assert.Contains(before, document.ToHtml());
        Assert.Equal(before, InlinePlainText.Extract(table.RowInlines[0][0]));

        table.RemoveRow(0);
        table.AddRow(new[] { after });

        Assert.Equal(after, InlinePlainText.Extract(table.RowInlines[0][0]));
        Assert.Contains($">{after}</td>", document.ToHtml());
    }

    private static string NodeSignature(MarkdownSyntaxNode? node) =>
        node == null ? "<none>" : node.Kind + "|" + node.SourceSpan?.ToString() + "|" + node.Literal;
}
