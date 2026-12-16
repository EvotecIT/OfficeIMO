using DocumentFormat.OpenXml.Wordprocessing;
using OfficeIMO.Html;
using OfficeIMO.Word;
using OfficeIMO.Word.Html;
using Xunit;
using M = DocumentFormat.OpenXml.Math;

namespace OfficeIMO.Tests;

public partial class HtmlWordGapClosure {
    [Fact]
    public void HtmlToWord_TransparentContainersPreserveTheEffectiveBackdrop() {
        const string html = """
            <div style="background-color:#0000ff">
              <div style="background-color:transparent">
                <div style="background-color:rgba(255,0,0,0.5)">Text</div>
              </div>
            </div>
            """;

        using WordDocument document = HtmlConversionDocument.Parse(html).ToWord();
        WordParagraph paragraph = Assert.Single(
            document.Paragraphs,
            candidate => candidate.Text == "Text");

        Assert.Equal(OfficeColor.Parse("800080"), paragraph.ParagraphFillColor);
    }

    [Fact]
    public void WordToHtml_NonDefaultMarkedTextHighlightIsAppliedToTheMarkElement() {
        using WordDocument source = WordDocument.Create();
        using WordDocument styled = WordPackageFixture.Edit(source, package => WordPackageFixture.Styles(package).Append(
            new Style(
                new StyleName { Val = "Marked text" },
                new StyleRunProperties(new Highlight { Val = HighlightColorValues.Green })) {
                Type = StyleValues.Character,
                StyleId = "HtmlMarkedText"
            }));
        WordParagraph regular = styled.AddParagraph("Regular");
        regular.CharacterStyleId("HtmlMarkedText");
        styled.AddParagraph();
        using WordDocument document = WordPackageFixture.Edit(styled, package =>
            WordPackageFixture.Body(package).Elements<Paragraph>().Last().Append(
                new Run(
                    new RunProperties(new RunStyle { Val = "HtmlMarkedText" }),
                    new Text("Adjacent")),
                new M.OfficeMath(new M.Run(new M.Text("x")))));

        string html = document.ToHtml(new WordHtmlExportOptions { IncludeRunHighlightStyles = true });

        Assert.Contains(
            """<mark style="background-color:#00ff00">Regular</mark>""",
            html,
            StringComparison.OrdinalIgnoreCase);
        Assert.Contains(
            """<mark style="background-color:#00ff00">Adjacent</mark>""",
            html,
            StringComparison.OrdinalIgnoreCase);
    }

    [Fact]
    public void WordTableCell_AddHtml_PercentageImageUsesTheCellContentWidth() {
        using WordDocument document = WordDocument.Create();
        WordTableCell cell = document.AddTable(1, 2).Rows[0].Cells[0];
        int expectedContentWidth = Assert.IsType<int>(
            WordTable.EstimateCellContentWidthInDxa(document, cell.CellNode));
        WordSection laterSection = document.AddSection();
        laterSection.PageSetup.Size.Width = global::OfficeIMO.OfficeLength.Points(1000D);
        laterSection.PageSetup.Margins.Left = global::OfficeIMO.OfficeLength.Points(25D);
        laterSection.PageSetup.Margins.Right = global::OfficeIMO.OfficeLength.Points(25D);

        cell.AddHtml(HtmlConversionDocument.Parse(
            $"""<img style="width:100%" src="data:image/png;base64,{ValidPng}" alt="Cell image">"""));

        WordImage image = Assert.Single(document.Images);
        Assert.Equal(expectedContentWidth / 15D, (image.Width?.ToPixels())!.Value, precision: 3);
    }

    [Fact]
    public void HtmlToWord_ModernRgbBackgroundSyntaxPreservesColorAndAlpha() {
        using WordDocument document = HtmlConversionDocument
            .Parse("""<div style="background-color:rgb(100% 0% 50% / 0.5)">Text</div>""")
            .ToWord();
        WordParagraph paragraph = Assert.Single(
            document.Paragraphs,
            candidate => candidate.Text == "Text");

        Assert.Equal(OfficeColor.Parse("FF80C0"), paragraph.ParagraphFillColor);
    }

    [Theory]
    [InlineData("border:solid red")]
    [InlineData("border-left-style:solid;border-left-color:red")]
    public void HtmlToWord_OmittedBlockBorderWidthUsesCssMedium(string style) {
        string html = $"""<div style="{style}">Text</div>""";

        using WordDocument document = HtmlConversionDocument.Parse(html).ToWord();
        WordParagraph paragraph = Assert.Single(
            document.Paragraphs,
            candidate => candidate.Text == "Text");

        Assert.Equal(WordBorderStyle.Single, paragraph.Borders.LeftStyle);
        Assert.Equal(OfficeLength.Points(2.25), paragraph.Borders.LeftSize);
    }
}
