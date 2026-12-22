using OfficeIMO.Html;
using OfficeIMO.Markdown;
using OfficeIMO.Markdown.Html;
using Xunit;

namespace OfficeIMO.Tests;

public sealed class Markdown_CustomRenderer_Isolation_Tests {
    [Fact]
    public void CustomBlocksAndInlinesCannotChangeTheCallersHtmlOptions() {
        MarkdownDocument document = MarkdownDocument.Create();
        document.Add(new TitleChangingBlock());
        document.Add(new ParagraphBlock(new InlineSequence().AddRaw(new TitleChangingInline())));
        var options = new MarkdownHtmlExportOptions { DocumentOutput = { Title = "Original" } };

        string html = document.ToHtml(options);

        Assert.Contains("block saw Original", html, StringComparison.Ordinal);
        Assert.Contains("inline saw ", html, StringComparison.Ordinal);
        Assert.Equal("Original", options.DocumentOutput.Title);
        Assert.Equal(html, document.ToHtml(options));
    }

    [Fact]
    public void CustomHtmlConverterCanNavigateBetweenTheBlocksOfAQuote() {
        MarkdownObject? sibling = null;
        var options = new HtmlMarkdownExportOptions();
        options.ElementBlockConverters.Add(new MarkdownHtmlBlockConverter("quote-reader", "Quote reader", context => {
            if (!string.Equals(context.Element.LocalName, "x-note", StringComparison.OrdinalIgnoreCase)) return null;
            IReadOnlyList<IMarkdownBlock> blocks = context.ConvertChildNodesToBlocks();
            sibling = ((MarkdownObject)Assert.IsType<QuoteBlock>(Assert.Single(blocks)).ChildBlocks[0]).NextSibling;
            return blocks;
        }));

        using MarkdownDocument _ = HtmlConversionDocument.Parse("<x-note><blockquote><p>One</p><p>Two</p></blockquote></x-note>").ToMarkdown(options);

        Assert.Equal("Two", Assert.IsType<ParagraphBlock>(sibling).Inlines.RenderMarkdown());
    }

    private sealed class TitleChangingBlock : MarkdownBlock, IMarkdownBlock, IContextualHtmlMarkdownBlock {
        string IMarkdownBlock.RenderMarkdown() => "block";
        string IMarkdownBlock.RenderHtml() => "<p>block</p>";
        string IContextualHtmlMarkdownBlock.RenderHtml(MarkdownBodyRenderContext context) {
            string title = context.Options.DocumentOutput.Title ?? string.Empty;
            context.Options.DocumentOutput.Title = "Changed";
            return "<p>block saw " + title + "</p>";
        }
    }

    private sealed class TitleChangingInline : MarkdownInline, IRenderableMarkdownInline, IContextualHtmlMarkdownInline {
        public string RenderMarkdown() => "inline";
        public string RenderHtml() => "inline";
        string IContextualHtmlMarkdownInline.RenderHtml(MarkdownHtmlExportOptions options) {
            string title = options.DocumentOutput.Title ?? string.Empty;
            options.DocumentOutput.Title = "Changed";
            return "inline saw " + title;
        }
    }
}
