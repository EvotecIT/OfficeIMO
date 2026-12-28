using OfficeIMO.Html;
using OfficeIMO.Markdown;
using OfficeIMO.Markdown.Html;
using Xunit;

namespace OfficeIMO.Tests;

public sealed class MarkdownHtmlToMarkdownCompatibilityTests {
    [Fact]
    public void HtmlToMarkdown_SmartHref_EmitsPlainTextForSelfLinks() {
        const string html = """
<p>
  <a href="https://example.com">https://example.com</a>
  <a href="mailto:user@example.com">user@example.com</a>
  <a href="tel:+15551234567">+15551234567</a>
  <a href="https://example.com/docs">Docs</a>
</p>
""";

        string markdown = Normalize(OfficeIMO.Html.HtmlConversionDocument.Parse(html).ToMarkdown(new HtmlMarkdownExportOptions {
            SmartHref = true
        }).ToMarkdown());

        Assert.Contains("https://example.com user@example.com [+15551234567](tel:+15551234567) [Docs](https://example.com/docs)", markdown, StringComparison.Ordinal);
        Assert.DoesNotContain("[https://example.com]", markdown, StringComparison.Ordinal);
        Assert.DoesNotContain("[user@example.com]", markdown, StringComparison.Ordinal);
    }

    [Fact]
    public void HtmlToMarkdown_SmartHref_IgnoresTheCaseOfALastLetterWrittenAsASurrogatePair() {
        const string html = "<p><a href=\"https://example.test/\U00010400\">https://example.test/\U00010428</a></p>";

        MarkdownDocument document = HtmlConversionDocument.Parse(html).ToMarkdown(new HtmlMarkdownExportOptions { SmartHref = true });

        ParagraphBlock paragraph = Assert.IsType<ParagraphBlock>(Assert.Single(document.Blocks));
        Assert.DoesNotContain(paragraph.Inlines.Nodes, node => node is LinkInline);
    }

    [Fact]
    public void HtmlToMarkdown_TableRowTextDoesNotDependOnHowTheDocumentWasWritten() {
        const string html = "<table><tr><th>Name</th></tr><tr><td>a_ &lt;b&gt;</td></tr><tr><td>second</td></tr></table>";
        MarkdownDocument document = HtmlConversionDocument.Parse(html).ToMarkdown();
        TableBlock table = Assert.Single(document.DescendantTables());
        var options = new MarkdownSaveOptions { TextEscapingMode = MarkdownTextEscapingMode.LiteralBackslash };
        options.BlockRenderExtensions.Add(new MarkdownBlockMarkdownRenderExtension("rows", typeof(TableBlock),
            (block, _) => string.Join("\n", ((TableBlock)block).Rows.Select(row => row[0]))));

        string written = Normalize(document.ToMarkdown(options));

        Assert.Equal("a\\_ \\<b>\nsecond", written);
        table.RemoveRow(0);
        Assert.Equal("| Name |\n| --- |\n| second |", Normalize(document.ToMarkdown()));
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void HtmlToMarkdown_EditedTableCellDoesNotDependOnWhetherRowsWereRead(bool readRowsFirst) {
        const string html = "<table><tr><th>Name</th></tr><tr><td>first</td></tr></table>";
        MarkdownDocument document = HtmlConversionDocument.Parse(html).ToMarkdown();
        TableBlock table = Assert.Single(document.Blocks.OfType<TableBlock>());
        if (readRowsFirst) Assert.Equal("first", table.Rows[0][0]);

        ParagraphBlock paragraph = Assert.IsType<ParagraphBlock>(Assert.Single(table.GetCell(0, 0)!.ChildBlocks));
        paragraph.Inlines.Text(" edited");

        Assert.Equal("| Name |\n| --- |\n| first edited |", Normalize(document.ToMarkdown()));
        Assert.Equal("first", table.Rows[0][0]);
        table.AddRow("second");
        Assert.Equal("| Name |\n| --- |\n| first |\n| second |", Normalize(document.ToMarkdown()));
    }

    [Fact]
    public void HtmlToMarkdown_FiltersElementsWithSelectorsAndPredicates() {
        const string html = """
<article>
  <p>Keep</p>
  <aside class="ad">Advertisement</aside>
  <p data-skip="true">Drop me</p>
</article>
""";

        var options = new HtmlMarkdownExportOptions();
        options.ExcludeSelectors.Add(".ad");
        options.ElementFilters.Add(element => string.Equals(element.GetAttribute("data-skip"), "true", StringComparison.Ordinal));

        string markdown = Normalize(OfficeIMO.Html.HtmlConversionDocument.Parse(html).ToMarkdown(options).ToMarkdown());

        Assert.Equal("Keep", markdown);
    }

    [Fact]
    public void HtmlToMarkdown_FiltersBaseElementBeforeResolvingRelativeUrls() {
        const string html = """
<html>
  <head><base href="https://external.example/"></head>
  <body><p><a href="guide">Guide</a></p></body>
</html>
""";

        var options = new HtmlMarkdownExportOptions {
            BaseUri = new Uri("https://docs.example/root/")
        };
        options.ExcludeSelectors.Add("base");

        string markdown = Normalize(OfficeIMO.Html.HtmlConversionDocument.Parse(html).ToMarkdown(options).ToMarkdown());

        Assert.Equal("[Guide](https://docs.example/root/guide)", markdown);
    }

    [Fact]
    public void HtmlToMarkdown_TagAliases_MapUnsupportedTagsToBuiltInConverters() {
        const string html = "<p><highlight>Important</highlight> and <custom-bold>bold</custom-bold></p>";

        var options = new HtmlMarkdownExportOptions {
            UnknownInlineHandling = MarkdownHtmlUnknownTagHandling.Bypass
        };
        options.TagAliases["highlight"] = "mark";
        options.TagAliases["custom-bold"] = "strong";

        string markdown = Normalize(OfficeIMO.Html.HtmlConversionDocument.Parse(html).ToMarkdown(options).ToMarkdown());

        Assert.Equal("==Important== and **bold**", markdown);
    }

    [Fact]
    public void HtmlToMarkdown_TagAliases_MapStructuredChildrenToBuiltInConverters() {
        const string html = "<custom-list><custom-item>First</custom-item><custom-item><strong>Second</strong></custom-item></custom-list>";

        var options = new HtmlMarkdownExportOptions();
        options.TagAliases["custom-list"] = "ul";
        options.TagAliases["custom-item"] = "li";

        string markdown = Normalize(OfficeIMO.Html.HtmlConversionDocument.Parse(html).ToMarkdown(options).ToMarkdown());

        Assert.Equal("- First\n- **Second**", markdown);
    }

    [Fact]
    public void HtmlToMarkdown_TagAliases_MapMediaChildrenToBuiltInConverters() {
        const string html = """
<custom-figure>
  <custom-picture>
    <custom-img src="media/photo.png" alt="Photo">
  </custom-picture>
  <custom-caption>Caption text</custom-caption>
</custom-figure>
""";

        var options = new HtmlMarkdownExportOptions {
            BaseUri = new Uri("https://example.com/docs/")
        };
        options.TagAliases["custom-figure"] = "figure";
        options.TagAliases["custom-picture"] = "picture";
        options.TagAliases["custom-img"] = "img";
        options.TagAliases["custom-caption"] = "figcaption";

        var document = HtmlConversionDocument.Parse(html).ToMarkdown(options);
        var image = Assert.IsType<ImageBlock>(Assert.Single(document.Blocks));

        Assert.Equal("https://example.com/docs/media/photo.png", image.Path);
        Assert.Equal("Photo", image.AltText);
        Assert.Equal("Caption text", image.Caption);
    }

    [Fact]
    public void HtmlToMarkdown_TagAliases_MapPictureSourcesToPreferredImagePath() {
        const string html = """
<custom-picture>
  <custom-source srcset="large.png 2x">
  <custom-img src="small.png" alt="Photo">
</custom-picture>
""";

        var options = new HtmlMarkdownExportOptions {
            BaseUri = new Uri("https://example.com/docs/")
        };
        options.TagAliases["custom-picture"] = "picture";
        options.TagAliases["custom-source"] = "source";
        options.TagAliases["custom-img"] = "img";

        var document = HtmlConversionDocument.Parse(html).ToMarkdown(options);
        var image = Assert.IsType<ImageBlock>(Assert.Single(document.Blocks));
        var source = Assert.Single(image.PictureSources);

        Assert.Equal("https://example.com/docs/large.png", image.Path);
        Assert.Equal("https://example.com/docs/small.png", image.PictureFallbackPath);
        Assert.Equal("https://example.com/docs/large.png", source.Path);
        Assert.Equal("Photo", image.AltText);
    }

    [Fact]
    public void HtmlToMarkdown_TagAliases_MapStandaloneParagraphMediaToImageBlock() {
        const string html = """
<p><custom-img src="photo.png" alt="Photo"></custom-img></p>
""";

        var options = new HtmlMarkdownExportOptions {
            BaseUri = new Uri("https://example.com/docs/")
        };
        options.TagAliases["custom-img"] = "img";

        var document = HtmlConversionDocument.Parse(html).ToMarkdown(options);
        var image = Assert.IsType<ImageBlock>(Assert.Single(document.Blocks));

        Assert.Equal("https://example.com/docs/photo.png", image.Path);
        Assert.Equal("Photo", image.AltText);
    }

    [Fact]
    public void HtmlToMarkdown_PictureFallbackImageKeepsLazyImageSourceAheadOfPlaceholder() {
        const string html = """
<picture>
  <img src="transparent.gif" data-src="real.png" alt="Photo">
</picture>
""";

        var options = new HtmlMarkdownExportOptions {
            BaseUri = new Uri("https://example.com/docs/")
        };

        var document = HtmlConversionDocument.Parse(html).ToMarkdown(options);
        var image = Assert.IsType<ImageBlock>(Assert.Single(document.Blocks));

        Assert.Equal("https://example.com/docs/real.png", image.Path);
        Assert.Equal("https://example.com/docs/real.png", image.PictureFallbackPath);
        Assert.Equal("Photo", image.AltText);
    }

    [Fact]
    public void HtmlToMarkdown_PassThroughTags_PreserveOriginalHtmlEvenForKnownTags() {
        const string html = "<p>Keep <strong>literal</strong></p>";

        var options = new HtmlMarkdownExportOptions();
        options.PassThroughTags.Add("strong");

        string markdown = Normalize(OfficeIMO.Html.HtmlConversionDocument.Parse(html).ToMarkdown(options).ToMarkdown());

        Assert.Equal("Keep <strong>literal</strong>", markdown);
    }

    [Fact]
    public void HtmlToMarkdown_PassThroughKeepsAnAnchorAtTheStartOfAListItem() {
        const string html = """
            <p><a href="#note">Go to note</a></p>
            <ul><li><a id="note"></a>Note</li><li>&lt;a id="literal"&gt;&lt;/a&gt;Literal</li></ul>
            """;
        var options = new HtmlMarkdownExportOptions();
        options.PassThroughTags.Add("a");

        string markdown = Normalize(HtmlConversionDocument.Parse(html).ToMarkdown(options).ToMarkdown());

        Assert.Contains("""<a href="#note">Go to note</a>""", markdown, StringComparison.Ordinal);
        Assert.Contains("""- <a id="note"></a>Note""", markdown, StringComparison.Ordinal);
        Assert.DoesNotContain("""- <a id="literal"></a>Literal""", markdown, StringComparison.Ordinal);
        Assert.Contains("Literal", markdown, StringComparison.Ordinal);
    }

    [Fact]
    public void HtmlToMarkdown_UnknownBlockHandling_CanBypassDropPreserveOrRaise() {
        const string html = "<x-card><p>Inner <strong>text</strong></p></x-card>";

        string bypassed = Normalize(OfficeIMO.Html.HtmlConversionDocument.Parse(html).ToMarkdown(new HtmlMarkdownExportOptions {
            UnknownBlockHandling = MarkdownHtmlUnknownTagHandling.Bypass
        }).ToMarkdown());
        string dropped = Normalize(OfficeIMO.Html.HtmlConversionDocument.Parse(html).ToMarkdown(new HtmlMarkdownExportOptions {
            UnknownBlockHandling = MarkdownHtmlUnknownTagHandling.Drop
        }).ToMarkdown());
        string preserved = Normalize(OfficeIMO.Html.HtmlConversionDocument.Parse(html).ToMarkdown(new HtmlMarkdownExportOptions {
            UnknownBlockHandling = MarkdownHtmlUnknownTagHandling.Preserve
        }).ToMarkdown());
        string bypassedInlineOnly = Normalize(OfficeIMO.Html.HtmlConversionDocument.Parse("<custom-widget><strong>Custom</strong> payload</custom-widget>").ToMarkdown(new HtmlMarkdownExportOptions {
            UnknownBlockHandling = MarkdownHtmlUnknownTagHandling.Bypass
        }).ToMarkdown());
        string droppedInlineOnly = Normalize(OfficeIMO.Html.HtmlConversionDocument.Parse("<custom-widget><strong>Custom</strong> payload</custom-widget>").ToMarkdown(new HtmlMarkdownExportOptions {
            UnknownBlockHandling = MarkdownHtmlUnknownTagHandling.Drop
        }).ToMarkdown());

        Assert.Equal("Inner **text**", bypassed);
        Assert.Equal("**Custom** payload", bypassedInlineOnly);
        Assert.Equal(string.Empty, droppedInlineOnly);
        Assert.Equal(string.Empty, dropped);
        Assert.Contains("<x-card>", preserved, StringComparison.Ordinal);
        Assert.Throws<NotSupportedException>(() => OfficeIMO.Html.HtmlConversionDocument.Parse(html).ToMarkdown(new HtmlMarkdownExportOptions {
            UnknownBlockHandling = MarkdownHtmlUnknownTagHandling.Raise
        }));
        Assert.Throws<NotSupportedException>(() => OfficeIMO.Html.HtmlConversionDocument.Parse("<custom-widget>payload</custom-widget>").ToMarkdown(new HtmlMarkdownExportOptions {
            UnknownBlockHandling = MarkdownHtmlUnknownTagHandling.Raise
        }));
    }

    [Fact]
    public void HtmlToMarkdown_UnknownInlineHandling_CanBypassDropPreserveOrRaise() {
        const string html = "<p>Before <x-chip>inside</x-chip> after</p>";

        string bypassed = Normalize(OfficeIMO.Html.HtmlConversionDocument.Parse(html).ToMarkdown(new HtmlMarkdownExportOptions {
            UnknownInlineHandling = MarkdownHtmlUnknownTagHandling.Bypass
        }).ToMarkdown());
        string dropped = Normalize(OfficeIMO.Html.HtmlConversionDocument.Parse(html).ToMarkdown(new HtmlMarkdownExportOptions {
            UnknownInlineHandling = MarkdownHtmlUnknownTagHandling.Drop
        }).ToMarkdown());
        string preserved = Normalize(OfficeIMO.Html.HtmlConversionDocument.Parse(html).ToMarkdown(new HtmlMarkdownExportOptions {
            UnknownInlineHandling = MarkdownHtmlUnknownTagHandling.Preserve
        }).ToMarkdown());

        Assert.Equal("Before inside after", bypassed);
        Assert.Contains("Before", dropped, StringComparison.Ordinal);
        Assert.Contains("after", dropped, StringComparison.Ordinal);
        Assert.DoesNotContain("inside", dropped, StringComparison.Ordinal);
        Assert.DoesNotContain("x-chip", dropped, StringComparison.Ordinal);
        Assert.Equal("Before <x-chip>inside</x-chip> after", preserved);
        Assert.Throws<NotSupportedException>(() => OfficeIMO.Html.HtmlConversionDocument.Parse(html).ToMarkdown(new HtmlMarkdownExportOptions {
            UnknownInlineHandling = MarkdownHtmlUnknownTagHandling.Raise
        }));
    }

    [Fact]
    public void HtmlToMarkdown_UnknownInlineFlow_DoesNotCreateParagraphBoundaries() {
        const string html = "Hello <x-chip>world</x-chip>!";

        string bypassed = Normalize(OfficeIMO.Html.HtmlConversionDocument.Parse(html).ToMarkdown(new HtmlMarkdownExportOptions {
            UnknownBlockHandling = MarkdownHtmlUnknownTagHandling.Bypass
        }).ToMarkdown());
        string dropped = Normalize(OfficeIMO.Html.HtmlConversionDocument.Parse(html).ToMarkdown(new HtmlMarkdownExportOptions {
            UnknownBlockHandling = MarkdownHtmlUnknownTagHandling.Drop
        }).ToMarkdown());

        Assert.Equal("Hello world!", bypassed);
        Assert.Equal("Hello !", dropped);
    }

    [Fact]
    public void HtmlToMarkdown_GitHubProfile_UsesSmartHrefAndPipeTables() {
        const string html = """
<article>
  <p><a href="https://example.com">https://example.com</a></p>
  <table><tr><th>Name</th><th>Value</th></tr><tr><td>Area</td><td>Markdown</td></tr></table>
</article>
""";

        string markdown = Normalize(OfficeIMO.Html.HtmlConversionDocument.Parse(html).ToMarkdown(HtmlMarkdownExportOptions.CreateGitHubFlavoredMarkdownProfile()).ToMarkdown());

        Assert.Contains("https://example.com", markdown, StringComparison.Ordinal);
        Assert.DoesNotContain("[https://example.com]", markdown, StringComparison.Ordinal);
        Assert.Contains("| Name | Value |", markdown, StringComparison.Ordinal);
        Assert.Contains("| --- | --- |", markdown, StringComparison.Ordinal);
    }

    [Fact]
    public void HtmlToMarkdown_CommonMarkProfile_UsesRawHtmlForTablesAndKeepsExplicitSelfLinks() {
        const string html = """
<article>
  <p><a href="https://example.com">https://example.com</a></p>
  <p><del>old</del> and <mark>new</mark></p>
  <ul><li><input type="checkbox" checked>Done</li><li><input type="checkbox">Open</li></ul>
  <table><tr><th>Name</th><th>Value</th></tr><tr><td>Area</td><td>Markdown</td></tr></table>
</article>
""";

        using var destination = new MemoryStream();
        OfficeIMO.Html.HtmlConversionDocument.Parse(html).SaveAsMarkdown(destination, HtmlMarkdownExportOptions.CreateCommonMarkProfile());
        string markdown = Normalize(Encoding.UTF8.GetString(destination.ToArray()));

        Assert.Contains("[https://example.com](https://example.com)", markdown, StringComparison.Ordinal);
        Assert.Contains("<del>old</del>", markdown, StringComparison.Ordinal);
        Assert.Contains("<mark>new</mark>", markdown, StringComparison.Ordinal);
        Assert.DoesNotContain("~~old~~", markdown, StringComparison.Ordinal);
        Assert.DoesNotContain("==new==", markdown, StringComparison.Ordinal);
        Assert.Contains("<input", markdown, StringComparison.Ordinal);
        Assert.DoesNotContain("- [x]", markdown, StringComparison.Ordinal);
        Assert.DoesNotContain("- [ ]", markdown, StringComparison.Ordinal);
        Assert.Contains("<table>", markdown, StringComparison.Ordinal);
        Assert.Contains("<th>Name</th>", markdown, StringComparison.Ordinal);
        Assert.DoesNotContain("| Name | Value |", markdown, StringComparison.Ordinal);
    }

    [Fact]
    public void HtmlToMarkdown_CommonMarkProfile_EscapesLineStartsThatWouldBecomeBlocks() {
        const string html = "<p># not heading</p><p>- not list</p>";

        using var destination = new MemoryStream();
        OfficeIMO.Html.HtmlConversionDocument.Parse(html).SaveAsMarkdown(destination, HtmlMarkdownExportOptions.CreateCommonMarkProfile());
        string markdown = Normalize(Encoding.UTF8.GetString(destination.ToArray()));

        Assert.Equal("\\# not heading\n\n\\- not list", markdown);
    }

    [Fact]
    public void HtmlToMarkdown_TagAliases_UnwrapRejectedAnchorHrefs() {
        const string html = "<custom-link href=\"javascript:alert(1)\"><img src=\"ok.png\" alt=\"Ok\"></custom-link>";

        var options = new HtmlMarkdownExportOptions {
            BaseUri = new Uri("https://example.com/docs/")
        };
        options.TagAliases["custom-link"] = "a";

        string markdown = Normalize(OfficeIMO.Html.HtmlConversionDocument.Parse(html).ToMarkdown(options).ToMarkdown());

        Assert.Equal("![Ok](https://example.com/docs/ok.png)", markdown);
        Assert.DoesNotContain("javascript:", markdown, StringComparison.OrdinalIgnoreCase);
    }

    private static string Normalize(string value) {
        return value.Replace("\r\n", "\n").Trim();
    }
}
