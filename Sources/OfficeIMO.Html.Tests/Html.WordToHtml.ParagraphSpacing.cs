using AngleSharp.Html.Parser;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;
using OfficeIMO.Word;
using OfficeIMO.Word.Html;
using Xunit;

namespace OfficeIMO.Tests;

public partial class HtmlWordToHtml {
    // Word spaces a paragraph by its direct formatting, then its paragraph style, then its table style, then the
    // document defaults. The page's paragraph rule carries the document's own spacing, and a paragraph that gets
    // other spacing, a zero included, writes it.
    [Fact]
    public void WordToHtml_ParagraphSpacing_FollowsTheStylesAndDocumentDefaults() {
        using WordDocument document = LoadSpacingDocument();

        string output = document.ToHtml(new WordHtmlExportOptions());

        var html = new HtmlParser().ParseDocument(output);
        string css = string.Concat(html.QuerySelectorAll("style").Select(_ => _.TextContent));
        Assert.Contains("p{margin-top:0;margin-bottom:6pt}", css, StringComparison.Ordinal);
        Assert.Contains("--office-paragraph-after:6pt", css, StringComparison.Ordinal);
        Assert.DoesNotContain("margin", InlineStyle(FindParagraph(html, "Body")), StringComparison.Ordinal);
        Assert.Contains("margin-bottom:0", InlineStyle(FindParagraph(html, "Tight")), StringComparison.Ordinal);
        string compact = InlineStyle(FindParagraph(html, "Compact"));
        Assert.Contains("margin-top:12pt", compact, StringComparison.Ordinal);
        Assert.Contains("margin-bottom:0", compact, StringComparison.Ordinal);
        Assert.Contains("margin-bottom:0", InlineStyle(FindParagraph(html, "Cell")), StringComparison.Ordinal);
        Assert.DoesNotContain("margin", InlineStyle(FindParagraph(html, "Same")), StringComparison.Ordinal);
    }

    // Word's single line is the font's own line height. The page's body takes the default paragraph style's
    // line spacing in the body font, and a paragraph whose table style spaces it otherwise writes its own.
    [Fact]
    public void WordToHtml_LineSpacing_FollowsTheStylesAndDocumentDefaults() {
        using WordDocument document = LoadSpacingDocument();

        string output = document.ToHtml(new WordHtmlExportOptions());

        var html = new HtmlParser().ParseDocument(output);
        string css = string.Concat(html.QuerySelectorAll("style").Select(_ => _.TextContent));
        Assert.Contains("body{line-height:1.1499}", css, StringComparison.Ordinal);
        Assert.DoesNotContain("line-height", InlineStyle(FindParagraph(html, "Body")), StringComparison.Ordinal);
        Assert.Contains("line-height:2.2998", InlineStyle(FindParagraph(html, "Cell")), StringComparison.Ordinal);
    }

    [Fact]
    public void WordToHtml_ParagraphSpacing_LeavesThePageRuleOutWithoutSpacingStyles() {
        using WordDocument document = LoadSpacingDocument();

        string output = document.ToHtml(new WordHtmlExportOptions { IncludeParagraphSpacingStyles = false });

        var html = new HtmlParser().ParseDocument(output);
        string css = string.Concat(html.QuerySelectorAll("style").Select(_ => _.TextContent));
        Assert.DoesNotContain("margin-bottom:6pt", css, StringComparison.Ordinal);
        Assert.DoesNotContain("margin", InlineStyle(FindParagraph(html, "Tight")), StringComparison.Ordinal);
        Assert.DoesNotContain("margin", InlineStyle(FindParagraph(html, "Cell")), StringComparison.Ordinal);
    }

    private static WordDocument LoadSpacingDocument() {
        var input = new MemoryStream();
        using (WordprocessingDocument package = WordprocessingDocument.Create(input, WordprocessingDocumentType.Document, true)) {
            MainDocumentPart main = package.AddMainDocumentPart();
            main.Document = new Document(new Body(
                SpacingParagraph("Body"),
                SpacingParagraph("Tight", new SpacingBetweenLines { After = "0" }),
                SpacingParagraph("Compact", new ParagraphStyleId { Val = "Compact" }),
                new Table(
                    new TableProperties(new TableStyle { Val = "Grid" }),
                    new TableGrid(new GridColumn { Width = "2000" }),
                    new TableRow(new TableCell(SpacingParagraph("Cell")))),
                // The default style named, so it inherits what the page's rule gives.
                SpacingParagraph("Same", new ParagraphStyleId { Val = "Normal" })));
            main.AddNewPart<StyleDefinitionsPart>().Styles = new Styles(
                new DocDefaults(
                    new RunPropertiesDefault(new RunPropertiesBaseStyle(new RunFonts { Ascii = "Times New Roman", HighAnsi = "Times New Roman" })),
                    new ParagraphPropertiesDefault(new ParagraphPropertiesBaseStyle(new SpacingBetweenLines { After = "120" }))),
                new Style(new StyleName { Val = "Normal" }) { Type = StyleValues.Paragraph, StyleId = "Normal", Default = true },
                new Style(new StyleName { Val = "Compact" }, new BasedOn { Val = "Normal" },
                    new StyleParagraphProperties(new SpacingBetweenLines { Before = "240", After = "0" })) {
                    Type = StyleValues.Paragraph, StyleId = "Compact"
                },
                new Style(new StyleName { Val = "Grid" },
                    new StyleParagraphProperties(new SpacingBetweenLines { After = "0", Line = "480", LineRule = LineSpacingRuleValues.Auto })) {
                    Type = StyleValues.Table, StyleId = "Grid"
                });
        }
        input.Position = 0;
        return WordDocument.Load(input);
    }

    private static Paragraph SpacingParagraph(string text, params OpenXmlElement[] properties) =>
        new(new ParagraphProperties(properties), new Run(new Text(text)));

    private static AngleSharp.Dom.IElement FindParagraph(AngleSharp.Dom.IDocument html, string text) =>
        html.QuerySelectorAll("p").Single(_ => _.TextContent == text);

    private static string InlineStyle(AngleSharp.Dom.IElement element) => element.GetAttribute("style") ?? string.Empty;
}
