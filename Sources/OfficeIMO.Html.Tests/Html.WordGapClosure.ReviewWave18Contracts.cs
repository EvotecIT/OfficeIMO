using DocumentFormat.OpenXml.Wordprocessing;
using OfficeIMO.Html;
using OfficeIMO.Word;
using OfficeIMO.Word.Html;
using Xunit;

namespace OfficeIMO.Tests;

public partial class HtmlWordGapClosure {
    [Fact]
    public void HtmlToWord_ContainerFramePreservesExistingTableCellBorders() {
        const string html = """
            <div style="border:2px solid red">
              <table><tr><td style="border:1px solid blue">Cell</td></tr></table>
            </div>
            """;

        using WordDocument document = HtmlConversionDocument.Parse(html).ToWord();
        WordTableCell cell = Assert.Single(Assert.Single(document.Tables).Rows).Cells[0];

        Assert.Equal(OfficeColor.Parse("0000FF"), cell.Borders.LeftColor);
        Assert.Equal(OfficeColor.Parse("0000FF"), cell.Borders.RightColor);
        Assert.Equal(OfficeColor.Parse("0000FF"), cell.Borders.TopColor);
        Assert.Equal(OfficeColor.Parse("0000FF"), cell.Borders.BottomColor);
    }

    [Fact]
    public void WordToHtml_CharacterStyleHighlightTakesPrecedenceOverRunShading() {
        using WordDocument source = WordDocument.Create();
        using WordDocument document = WordPackageFixture.Edit(source, package => WordPackageFixture.Styles(package).Append(
            new Style(
                new StyleName { Val = "Styled highlight" },
                new StyleRunProperties(new Highlight { Val = HighlightColorValues.Yellow })) {
                Type = StyleValues.Character,
                StyleId = "StyledHighlight"
            }));
        WordParagraph run = document.AddParagraph("Layered");
        run.SetCharacterStyleId("StyledHighlight");
        run.BackgroundColor = OfficeColor.Parse("FF0000");

        string html = document.ToHtml(new WordHtmlExportOptions { IncludeRunHighlightStyles = true });

        Assert.Contains("background-color:#ffff00", html, StringComparison.OrdinalIgnoreCase);
        Assert.DoesNotContain("background-color:#ff0000", html, StringComparison.OrdinalIgnoreCase);
    }

    [Fact]
    public void HtmlToWord_BlockBorderAlphaIsPreservedVisually() {
        const string html = """
            <div style="background-color:#0000ff;border-left-style:solid;border-left-width:1px;border-left-color:rgba(255,0,0,0)">Transparent</div>
            <div style="background-color:#0000ff;border-left-style:solid;border-left-width:1px;border-left-color:rgba(255,0,0,0.5)">Blended</div>
            """;

        using WordDocument document = HtmlConversionDocument.Parse(html).ToWord();
        WordParagraph transparent = Assert.Single(document.Paragraphs, paragraph => paragraph.Text == "Transparent");
        WordParagraph blended = Assert.Single(document.Paragraphs, paragraph => paragraph.Text == "Blended");

        Assert.Null(transparent.Borders.LeftStyle);
        Assert.Equal(WordBorderStyle.Single, blended.Borders.LeftStyle);
        Assert.Equal(OfficeColor.Parse("800080"), blended.Borders.LeftColor);
    }

    [Fact]
    public void HtmlToWord_MarginOnlyEmptyBlockMaterializesSpacing() {
        const string html = """
            <p>Before</p>
            <div style="margin-block:20px"></div>
            <p>After</p>
            """;

        using WordDocument document = HtmlConversionDocument.Parse(html).ToWord();
        WordParagraph spacing = Assert.Single(
            document.Paragraphs,
            paragraph => string.IsNullOrEmpty(paragraph.Text));

        Assert.Equal(300, checked((int?)(spacing.LineSpacingBefore?.ToTwips())));
        Assert.Equal(300, checked((int?)(spacing.LineSpacingAfter?.ToTwips())));
    }
}
