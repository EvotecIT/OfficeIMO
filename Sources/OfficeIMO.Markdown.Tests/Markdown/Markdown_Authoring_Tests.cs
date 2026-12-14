using OfficeIMO.Markdown;
using Xunit;

namespace OfficeIMO.Tests.MarkdownSuite;

public class Markdown_Authoring_Tests {
    [Fact]
    public void AddMethods_ReturnAttachedBlocksThatLaterEditsRender() {
        MarkdownDocument document = MarkdownDocument.Create();

        HeadingBlock heading = document.AddHeading("Status", 2);
        ParagraphBlock paragraph = document.AddParagraph("Ready");
        OrderedListBlock list = document.AddOrderedList(new[] { "One", "Two" }, start: 3);
        ImageBlock image = document.AddImage("chart.png", altText: "Chart");
        TableBlock table = document.AddTable(t => t.Headers("A", "B").Row("1", "2"));

        list.Start = 5;
        image.Caption = "Figure";

        Assert.Equal(new IMarkdownBlock[] { heading, paragraph, list, image, table }, document.Blocks);
        string markdown = document.ToMarkdown();
        Assert.Contains("## Status", markdown);
        Assert.Contains("5. One", markdown);
        Assert.Contains("![Chart](chart.png)", markdown);
        Assert.Contains("| A | B |", markdown);
    }

    [Theory]
    [InlineData(0)]
    [InlineData(7)]
    public void AddHeading_RejectsLevelsOutsideMarkdownRange(int level) {
        MarkdownDocument document = MarkdownDocument.Create();

        Assert.Throws<ArgumentOutOfRangeException>(() => document.AddHeading("Title", level));
        Assert.Empty(document.Blocks);
    }

    [Fact]
    public void CompositionMethods_WriteTheSameMarkdownAsTheAddMethods() {
        string[] features = { "Fast", "Typed" };

        MarkdownDocument composed = MarkdownDocument.Create()
            .H2("Status")
            .Paragraph("Ready")
            .Paragraph(p => p.Text("Built ").Bold("today"))
            .BulletList(features)
            .BulletList(list => list.Item("One").ItemTask("Two", done: true))
            .NumberedList(features, start: 3)
            .NumberedList(list => list.Item("First"))
            .DefinitionList(list => list.Item("Term", "Definition"))
            .HorizontalRule()
            .Quote(q => q.Paragraph("Quoted").Paragraph(p => p.Italic("aside")));

        MarkdownDocument added = MarkdownDocument.Create();
        added.AddHeading("Status", 2);
        added.AddParagraph("Ready");
        added.AddParagraph(p => p.Text("Built ").Bold("today"));
        added.AddList(features);
        added.AddList(list => list.Item("One").ItemTask("Two", done: true));
        added.AddOrderedList(features, start: 3);
        added.AddOrderedList(list => list.Item("First"));
        added.AddDefinitionList(list => list.Item("Term", "Definition"));
        added.Add(new HorizontalRuleBlock());
        QuoteBlock quote = added.Add(new QuoteBlock());
        quote.ChildBlocks.Add(new ParagraphBlock(new InlineSequence().Text("Quoted")));
        quote.ChildBlocks.Add(new ParagraphBlock(new InlineSequence().Italic("aside")));

        Assert.Equal(added.ToMarkdown(), composed.ToMarkdown());
    }

    [Fact]
    public void GeneratedVerbs_ChangeTheAttachedBlockLikeItsProperties() {
        MarkdownDocument byVerb = MarkdownDocument.Create();
        byVerb.AddOrderedList(new[] { "One", "Two" }).Start(4).MarkerDelimiter(')');
        byVerb.AddImage("chart.png", altText: "Chart").Caption("Figure").LinkUrl("https://example.com");

        MarkdownDocument byProperty = MarkdownDocument.Create();
        OrderedListBlock list = byProperty.AddOrderedList(new[] { "One", "Two" });
        list.Start = 4;
        list.MarkerDelimiter = ')';
        ImageBlock image = byProperty.AddImage("chart.png", altText: "Chart");
        image.Caption = "Figure";
        image.LinkUrl = "https://example.com";

        string markdown = byVerb.ToMarkdown();
        Assert.Equal(byProperty.ToMarkdown(), markdown);
        Assert.Contains("4) One", markdown);
        Assert.Contains("[![Chart](chart.png)](https://example.com)", markdown);
    }

    [Fact]
    public void GeneratedOptionVerbs_ConfigureTheRenderedOutputLikeTheirProperties() {
        MarkdownDocument document = MarkdownDocument.Create()
            .H1("Title")
            .Paragraph(p => p.Link("Site", "https://example.com"));

        MarkdownHtmlExportOptions byVerb = new MarkdownHtmlExportOptions { DocumentOutput = { Shell = OfficeHtmlShell.Document, Title = "Status report" } }
            .ArticleClass("report")
            .ExternalLinksTargetBlank();

        MarkdownHtmlExportOptions byProperty = new MarkdownHtmlExportOptions {
            DocumentOutput = { Shell = OfficeHtmlShell.Document, Title = "Status report" },
            ArticleClass = "report",
            ExternalLinksTargetBlank = true
        };

        string html = document.ToHtml(byVerb);
        Assert.Equal(document.ToHtml(byProperty), html);
        Assert.Contains("<title>Status report</title>", html);
        Assert.Contains("class=\"report\"", html);
        Assert.Contains("target=\"_blank\"", html);
    }
}
