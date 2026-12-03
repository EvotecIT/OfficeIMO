using DocumentFormat.OpenXml;
using OfficeIMO.Word;
using OfficeIMO.Word.Markdown;
using Xunit;
using W = DocumentFormat.OpenXml.Wordprocessing;

namespace OfficeIMO.Tests;

/// <summary>
/// An empty paragraph exports as a Markdown horizontal rule only when its bottom border is a visible border style; a
/// token that isn't a border style counts as no border.
/// </summary>
public sealed class WordMarkdownHorizontalRuleBorderTests {
    private const string WordNamespace = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";

    [Theory]
    [InlineData("single", true)]
    [InlineData("double", true)]
    [InlineData("none", false)]
    [InlineData("nil", false)]
    [InlineData("bogus", false)]
    public void AnEmptyParagraphIsARuleOnlyForAVisibleBottomBorder(string token, bool rule) {
        using var document = WordDocument.Create();
        document.AddParagraph("Before");
        WordParagraph empty = document.AddParagraph();
        document.AddParagraph("After");
        var bottom = new W.BottomBorder();
        bottom.SetAttribute(new OpenXmlAttribute("w", "val", WordNamespace, token));
        empty.Edit(p => {
            W.ParagraphProperties properties = p.ParagraphProperties ?? p.PrependChild(new W.ParagraphProperties());
            properties.AppendChild(new W.ParagraphBorders(bottom));
        });

        string markdown = document.ToMarkdown().ToMarkdown();

        Assert.Equal(rule, markdown.Split('\n').Any(line => line.Trim() == "---"));
    }
}
