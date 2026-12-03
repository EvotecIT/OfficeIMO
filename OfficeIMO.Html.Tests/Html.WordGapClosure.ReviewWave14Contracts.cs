using DocumentFormat.OpenXml.Wordprocessing;
using OfficeIMO.Html;
using OfficeIMO.Word;
using OfficeIMO.Word.Html;
using Xunit;

namespace OfficeIMO.Tests;

public partial class HtmlWordGapClosure {
    [Fact]
    public void HtmlToWord_TopLevelInlineImageStaysInTheSurroundingTextParagraph() {
        string html = $"""
            <body>before<img src="data:image/png;base64,{ValidPng}" alt="Inline">after</body>
        """;

        using WordDocument document = HtmlConversionDocument.Parse(html).ToWord();
        WordParagraph before = Assert.Single(
            document.Paragraphs,
            candidate => candidate.Text == "before");
        WordParagraph after = Assert.Single(
            document.Paragraphs,
            candidate => candidate.Text == "after");

        Assert.Equal(before.ParagraphNode, after.ParagraphNode);
        Assert.Single(WordPackageFixture.Xml(before).Descendants<DocumentFormat.OpenXml.Wordprocessing.Drawing>());
        Assert.Single(document.Images);
    }

    [Fact]
    public void HtmlToWord_InlineBackgroundAlphaIsPreservedThroughTransparencyOrCompositing() {
        const string html = """
            <p><span style="background-color:rgba(255,0,0,0)">transparent</span><span style="background-color:rgba(255,0,0,0.5)">half</span></p>
            """;

        using WordDocument document = HtmlConversionDocument.Parse(html).ToWord();
        WordParagraph transparent = Assert.Single(
            document.Paragraphs,
            run => run.Text == "transparent");
        WordParagraph half = Assert.Single(
            document.Paragraphs,
            run => run.Text == "half");

        Assert.Equal(transparent.ParagraphNode, half.ParagraphNode);
        Assert.Null(transparent.BackgroundColor);
        Assert.Equal(OfficeColor.Parse("FF8080"), half.BackgroundColor);
    }

    [Fact]
    public void WordToHtml_PercentageRunShadingUsesTheVisibleBlendedColor() {
        using WordDocument source = WordDocument.Create();
        source.AddParagraph("Pattern").BackgroundColor = OfficeColor.Parse("0000FF");
        using WordDocument document = WordPackageFixture.Edit(source, package => {
            Shading shading = WordPackageFixture.Body(package).Descendants<RunProperties>().Single().Shading!;
            shading.Val = ShadingPatternValues.Percent50;
            shading.Color = "FF0000";
        });

        string html = document.ToHtml(new WordHtmlExportOptions { IncludeRunHighlightStyles = true });

        Assert.Contains("background-color:#800080", html, StringComparison.OrdinalIgnoreCase);
        AssertRenderedWordBackgrounds(document, OfficeIMO.OfficeColor.FromRgb(128, 0, 128));
    }

    [Fact]
    public void HtmlToWord_LogicalSpacingConvertsEveryAcceptedAbsoluteUnit() {
        const string html = """
            <p style="margin-inline-start:1rem">rem</p>
            <p style="padding-block-start:1in">in</p>
            <p style="margin-inline-start:1cm">cm</p>
            <p style="margin-inline-start:1mm">mm</p>
            <p style="margin-inline-start:1pc">pc</p>
            <p style="margin-inline-start:1q">q</p>
            """;
        var options = new HtmlWordExportOptions {
            UnsupportedCssHandling = WordHtmlUnsupportedCssHandling.Error,
        };

        using WordDocument document = HtmlConversionDocument.Parse(html).ToWord(options);

        Assert.Equal(240, checked((int?)(FindParagraph(document, "rem").IndentationBefore?.ToTwips())));
        Assert.Equal(1440, checked((int?)(FindParagraph(document, "in").LineSpacingBefore?.ToTwips())));
        Assert.Equal(567, checked((int?)(FindParagraph(document, "cm").IndentationBefore?.ToTwips())));
        Assert.Equal(57, checked((int?)(FindParagraph(document, "mm").IndentationBefore?.ToTwips())));
        Assert.Equal(240, checked((int?)(FindParagraph(document, "pc").IndentationBefore?.ToTwips())));
        Assert.Equal(14, checked((int?)(FindParagraph(document, "q").IndentationBefore?.ToTwips())));
    }

    private static WordParagraph FindParagraph(WordDocument document, string text) =>
        Assert.Single(document.Paragraphs, paragraph => paragraph.Text == text);
}
