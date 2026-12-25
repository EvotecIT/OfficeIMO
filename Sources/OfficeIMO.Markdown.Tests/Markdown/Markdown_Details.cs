using OfficeIMO.Markdown;
using Xunit;

namespace OfficeIMO.Tests {
    public partial class Markdown {
        [Fact]
        public void Builder_Creates_Details_Block() {
            var doc = MarkdownDocument.Create();
            doc.AddDetails("More info", body => body.AddParagraph("Hidden text"));

            var details = Assert.IsType<DetailsBlock>(doc.Blocks[0]);
            Assert.False(details.Open);
            Assert.Equal("More info", Assert.IsType<MarkdownTextRun>(details.Summary!.Inlines.Nodes[0]).Text);
            var child = Assert.Single(details.ChildBlocks);
            Assert.IsType<ParagraphBlock>(child);
            Assert.Equal("<details>\n<summary>More info</summary>\n\nHidden text\n</details>", ((IMarkdownBlock)details).RenderMarkdown());
            Assert.Equal("<details>\n<summary>More info</summary>\n\n<p>Hidden text</p>\n</details>", ((IMarkdownBlock)details).RenderHtml());
        }

        [Theory]
        [InlineData("<summary>S</summary>\n[x]: /right\n</details>\n")]
        [InlineData("<summary>S</summary>\n</details>\n[x]: /right\n")]
        [InlineData("<summary>\nS\n</summary>\n[x]: /right\n</details>\n")]
        [InlineData("<summary>\n[x]: /wrong\n</summary>\n[x]: /right\n</details>\n")]
        [InlineData("<summary>S</summary>\n\n<div>\n</details>\n\n<summary>\n[x]: /wrong\n</summary>\n\n[x]: /right\n")]
        [InlineData("<summary>S\n</details>\n\n[x]: /right\n\n<details>\n<summary>S</summary>\n</details>\n")]
        [InlineData("<div>\n<details>\n</details>\n[x]: /wrong\n</div>\n\n</details>\n\n[x]: /right\n")]
        [InlineData("<div>\n<details>\n</details>\n</details>\n[x]: /right\n\n")]
        public void Reader_Finds_Link_Definitions_Directly_After_A_Summary(string afterOpeningTag) {
            string html = OfficeIMO.Markdown.MarkdownDocument.Parse("[x]\n\n<details>\n" + afterOpeningTag).ToHtml();

            Assert.Contains("<a href=\"/right\">x</a>", html);
        }

        [Fact]
        public void Reader_Finds_Link_Definitions_Inside_A_Tag_Whose_Name_Only_Starts_With_Details() {
            string html = OfficeIMO.Markdown.MarkdownDocument.Parse("[x]\n\n<details-widget><summary>\n\n[x]: /right\n\n</summary>\n</details-widget>\n").ToHtml();

            Assert.Contains("<a href=\"/right\">x</a>", html);
        }

        [Fact]
        public void Reader_Finds_Link_Definitions_In_A_Summary_That_Is_Text() {
            var options = MarkdownLoadOptions.CreateOfficeIMOProfile();
            options.HtmlBlocks = false;

            string html = OfficeIMO.Markdown.MarkdownDocument.Parse("[x]\n\n<details>\n<summary>\n\n[x]: /right\n\n</summary>\n</details>\n", options).ToHtml();

            Assert.Contains("<a href=\"/right\">x</a>", html);
        }

        [Fact]
        public void Reader_RoundTrips_Details_Html() {
            string markdown = "<details open>\n<summary>  Expand  </summary>\n\nParagraph text\n</details>";

            var doc = OfficeIMO.Markdown.MarkdownDocument.Parse(markdown);

            var details = Assert.IsType<DetailsBlock>(doc.Blocks[0]);
            Assert.True(details.Open);
            var summaryText = Assert.IsType<MarkdownTextRun>(details.Summary!.Inlines.Nodes[0]);
            Assert.Equal("Expand", summaryText.Text);
            Assert.Equal("<details open>", details.OpeningTag);
            Assert.Equal("</details>", details.ClosingTag);
            Assert.Equal(new MarkdownSourceSpan(1, 1, 1, 14), details.OpeningTagSourceSpan);
            Assert.Equal(new MarkdownSourceSpan(5, 1, 5, 10), details.ClosingTagSourceSpan);
            Assert.Equal("<summary>", details.Summary.OpeningTag);
            Assert.Equal("  Expand  ", details.Summary.SourceText);
            Assert.Equal("</summary>", details.Summary.ClosingTag);
            Assert.Equal(new MarkdownSourceSpan(2, 1, 2, 9), details.Summary.OpeningTagSourceSpan);
            Assert.Equal(new MarkdownSourceSpan(2, 10, 2, 19), details.Summary.TextSourceSpan);
            Assert.Equal(new MarkdownSourceSpan(2, 20, 2, 29), details.Summary.ClosingTagSourceSpan);
            var child = Assert.Single(details.ChildBlocks);
            var paragraph = Assert.IsType<ParagraphBlock>(child);
            Assert.Equal("Paragraph text", paragraph.Inlines.RenderMarkdown());

            var html = ((IMarkdownBlock)details).RenderHtml();
            Assert.Equal("<details open>\n<summary>Expand</summary>\n\n<p>Paragraph text</p>\n</details>", html);
        }

        [Fact]
        public void Reader_Preserves_Details_Same_Line_Body_Source_Column() {
            string markdown = "<details>body</details>";

            var result = OfficeIMO.Markdown.MarkdownReader.ParseWithSyntaxTree(markdown);
            var details = Assert.IsType<DetailsBlock>(Assert.Single(result.Document.Blocks));
            var paragraph = Assert.IsType<ParagraphBlock>(Assert.Single(details.ChildBlocks));

            Assert.Equal(new MarkdownSourceSpan(1, 10, 1, 13), paragraph.SourceSpan);
            Assert.True(result.TryCreateSourceSlice(paragraph.SourceSpan!.Value, out var slice));
            Assert.Equal("body", slice.Text);
        }

        [Fact]
        public void Summary_RenderMarkdown_Preserves_Inline_Markup() {
            var summary = new SummaryBlock(new InlineSequence()
                .Text("Use ")
                .Bold("strong")
                .Text(" ")
                .Code("code"));
            var details = new DetailsBlock(summary, new[] { new ParagraphBlock(new InlineSequence().Text("Hidden text")) });

            var markdown = ((IMarkdownBlock)details).RenderMarkdown();
            var html = ((IMarkdownBlock)details).RenderHtml();

            Assert.Contains("<summary>", markdown, StringComparison.Ordinal);
            Assert.Contains("**strong**", markdown, StringComparison.Ordinal);
            Assert.Contains("`code`", markdown, StringComparison.Ordinal);
            Assert.DoesNotContain("<strong>", markdown, StringComparison.Ordinal);
            Assert.Contains("<summary>", html, StringComparison.Ordinal);
            Assert.Contains("<strong>strong</strong>", html, StringComparison.Ordinal);
            Assert.Contains("<code>code</code>", html, StringComparison.Ordinal);
            Assert.DoesNotContain("**strong**", html, StringComparison.Ordinal);
        }
    }
}
