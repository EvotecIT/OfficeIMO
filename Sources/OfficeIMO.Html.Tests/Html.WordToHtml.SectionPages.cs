using AngleSharp.Dom;
using AngleSharp.Html.Parser;
using OfficeIMO.Html;
using OfficeIMO.Word;
using OfficeIMO.Word.Html;
using Xunit;

namespace OfficeIMO.Tests;

// Every section after the first started a new page box, so a continuous section (Word's "columns from
// this point forward") split one Word page into two.
public class HtmlWordToHtmlSectionPages {
    private static readonly WordHtmlExportOptions SectionPages = new() { IncludeSectionMetadata = true, IncludeHeadersAndFooters = true };

    private static IElement[] PageBoxes(IDocument html) =>
        html.Body!.Children.Where(_ => _.ClassList.Contains("word-section")).ToArray();

    private static string[] Declarations(IElement element) =>
        (element.GetAttribute("style") ?? string.Empty).Split(new[] { ';' }, StringSplitOptions.RemoveEmptyEntries);

    private static WordDocument CreateHeadingOverTwoColumns(WordSectionBreakType breakType) {
        WordDocument document = WordDocument.Create();
        document.AddParagraph("Full-width heading");
        WordSection columns = document.AddSection(breakType);
        columns.ColumnCount = 2;
        columns.AddParagraph("Column body");
        return document;
    }

    [Theory]
    [InlineData(WordSectionBreakType.Continuous, "continuous")]
    [InlineData(WordSectionBreakType.NextColumn, "nextColumn")]
    public void SectionKeptOnThePageIsABlockInTheCurrentPageBox(WordSectionBreakType breakType, string start) {
        using WordDocument document = CreateHeadingOverTwoColumns(breakType);

        var html = new HtmlParser().ParseDocument(document.ToHtml(SectionPages));

        IElement page = Assert.Single(PageBoxes(html));
        IElement continued = Assert.Single(page.QuerySelectorAll("section.word-section-continued"));
        Assert.Equal("2", continued.GetAttribute("data-word-section"));
        Assert.Equal(start, continued.GetAttribute("data-section-start"));
        Assert.DoesNotContain(Declarations(continued), _ => _.StartsWith("break-before", StringComparison.Ordinal));
        Assert.Equal("Column body", Assert.Single(continued.QuerySelectorAll("div.word-columns")).TextContent);
        Assert.DoesNotContain("Full-width heading", continued.TextContent, StringComparison.Ordinal);
    }

    [Fact]
    public void PageStartingSectionAfterAContinuedOneStartsANewPageBox() {
        using WordDocument document = CreateHeadingOverTwoColumns(WordSectionBreakType.Continuous);
        WordSection next = document.AddSection(WordSectionBreakType.NextPage);
        next.ColumnCount = 1;
        next.AddParagraph("Next page");

        IElement[] pages = PageBoxes(new HtmlParser().ParseDocument(document.ToHtml(SectionPages)));

        Assert.Equal(new[] { "1", "3" }, pages.Select(_ => _.GetAttribute("data-word-section")));
        Assert.Contains("break-before:page", Declarations(pages[1]));
        Assert.Equal("Next page", pages[1].TextContent);
    }

    // Word cannot change the paper in the middle of a page, so a continuous section on other paper starts
    // on the next page.
    [Fact]
    public void ContinuousSectionOnOtherPaperStartsANewPageBox() {
        using WordDocument document = CreateHeadingOverTwoColumns(WordSectionBreakType.Continuous);
        document.Sections[1].PageSetup.Orientation = OfficePageOrientation.Landscape;

        IElement[] pages = PageBoxes(new HtmlParser().ParseDocument(document.ToHtml(SectionPages)));

        Assert.Equal(2, pages.Length);
        Assert.Equal("Landscape", pages[1].GetAttribute("data-page-orientation"));
        Assert.Equal("continuous", pages[1].GetAttribute("data-section-start"));
    }

    [Fact]
    public void PageKeepsItsOwnFooterAfterTheContinuedSection() {
        using WordDocument document = CreateHeadingOverTwoColumns(WordSectionBreakType.Continuous);
        document.Sections[0].PageSetup.Header.AddParagraph("Page head");
        document.Sections[0].PageSetup.Footer.AddParagraph("Page foot");

        IElement page = Assert.Single(PageBoxes(new HtmlParser().ParseDocument(document.ToHtml(SectionPages))));

        Assert.Equal("Page head", Assert.Single(page.QuerySelectorAll("header.word-header")).TextContent);
        IElement footer = Assert.Single(page.QuerySelectorAll("footer.word-footer"));
        Assert.Same(page, footer.ParentElement);
        Assert.Same(page.LastElementChild, footer);
    }

    // Word applies a continuous section's left and right margins from the break, and its top and bottom
    // margins from the next page.
    [Fact]
    public void ContinuedSectionMovesByItsSideMarginsAndReportsTheRest() {
        using WordDocument document = CreateHeadingOverTwoColumns(WordSectionBreakType.Continuous);
        document.Sections[0].PageSetup.Margins.Left = OfficeLength.Points(72);
        document.Sections[0].PageSetup.Margins.Right = OfficeLength.Points(72);
        document.Sections[1].PageSetup.Margins.Left = OfficeLength.Points(108);
        document.Sections[1].PageSetup.Margins.Right = OfficeLength.Points(54);
        document.Sections[1].PageSetup.Margins.Top = OfficeLength.Points(144);

        var result = document.ConvertToHtmlWithEvidence(SectionPages);

        IElement continued = Assert.Single(new HtmlParser().ParseDocument(result.RequireValue()).QuerySelectorAll("section.word-section-continued"));
        Assert.Equal(new[] { "margin-left:48px", "margin-right:-24px" }, Declarations(continued));
        Assert.Contains(result.Report.Diagnostics, _ => _.Code == "word-section-continued-page-setup-approximated");
    }

    [Fact]
    public void ContinuedSectionWithThePagesSetupIsNotReported() {
        using WordDocument document = CreateHeadingOverTwoColumns(WordSectionBreakType.Continuous);

        var result = document.ConvertToHtmlWithEvidence(SectionPages);

        Assert.DoesNotContain(result.Report.Diagnostics, _ => _.Code.StartsWith("word-section-continued", StringComparison.Ordinal));
    }

    [Theory]
    [InlineData(WordSectionBreakType.OddPage, "oddPage", "break-before:recto")]
    [InlineData(WordSectionBreakType.EvenPage, "evenPage", "break-before:verso")]
    public void OddAndEvenPageSectionsAskForTheirPageSide(WordSectionBreakType breakType, string start, string pageSide) {
        using WordDocument document = WordDocument.Create();
        document.AddParagraph("First");
        document.AddSection(breakType).AddParagraph("Second");

        var result = document.ConvertToHtmlWithEvidence(SectionPages);

        IElement[] pages = PageBoxes(new HtmlParser().ParseDocument(result.RequireValue()));
        Assert.Equal(2, pages.Length);
        Assert.Equal(start, pages[1].GetAttribute("data-section-start"));
        string[] declarations = Declarations(pages[1]);
        Assert.True(Array.IndexOf(declarations, "break-before:page") < Array.IndexOf(declarations, pageSide));
        Assert.Contains(result.Report.Diagnostics, _ => _.Code == "word-section-page-side-approximated");
    }

    [Fact]
    public void SectionStartsRoundTrip() {
        using WordDocument document = WordDocument.Create();
        document.AddParagraph("First page");
        document.AddSection(WordSectionBreakType.Continuous).AddParagraph("Same page");
        document.AddSection(WordSectionBreakType.NextPage).AddParagraph("Next page");
        document.AddSection(WordSectionBreakType.OddPage).AddParagraph("Odd page");

        string html = document.ToHtml(new WordHtmlExportOptions { IncludeSectionMetadata = true, DocumentOutput = { DefaultStyles = OfficeHtmlStyleDelivery.None } });
        var options = new HtmlWordExportOptions {
            SectionTagHandling = WordHtmlSectionTagHandling.WordSection,
            UnsupportedCssHandling = WordHtmlUnsupportedCssHandling.Error
        };
        HtmlToWordResult conversion = HtmlConversionDocument.Parse(html).ConvertToWordWithEvidence(options);
        using WordDocument roundTrip = conversion.Value;

        Assert.Equal(
            new[] { WordSectionBreakType.Continuous, WordSectionBreakType.NextPage, WordSectionBreakType.OddPage },
            roundTrip.Sections.Skip(1).Select(_ => _.BreakType));
        Assert.DoesNotContain(conversion.Report.Diagnostics, _ => _.Code.StartsWith("unsupported-css-", StringComparison.OrdinalIgnoreCase));
    }

    // Each page's footer is drawn after the section that follows has started, but keeps its own text width.
    [Fact]
    public void PageFooterIsLaidOutOnItsOwnPage() {
        using WordDocument document = WordDocument.Create();
        // A 468pt text column: a 234pt footer table is half of it.
        document.Sections[0].PageSetup.Footer.AddTable(1, 1).Width = WordTableWidth.Length(OfficeLength.Points(234));
        document.AddParagraph("First page");
        WordSection narrow = document.AddSection(WordSectionBreakType.NextPage);
        narrow.PageSetup.Margins.Left = OfficeLength.Points(180);
        narrow.AddParagraph("Narrow page");

        IElement first = PageBoxes(new HtmlParser().ParseDocument(document.ToHtml(SectionPages)))[0];

        Assert.StartsWith("width:50%", Assert.Single(first.QuerySelectorAll("footer table")).GetAttribute("style"), StringComparison.Ordinal);
    }

    [Fact]
    public void ContinuedSectionWithoutTheFirstPageVariantIsReported() {
        using WordDocument document = CreateHeadingOverTwoColumns(WordSectionBreakType.Continuous);
        document.Sections[0].PageSetup.DifferentFirstPage = true;
        document.Sections[0].PageSetup.Header.AddParagraph("Head");

        var result = document.ConvertToHtmlWithEvidence(SectionPages);

        Assert.Contains(result.Report.Diagnostics, _ => _.Code == "word-section-continued-page-setup-approximated");
    }

    [Fact]
    public void ContinuedSectionKeepsThePageBordersOnImport() {
        using WordDocument document = WordDocument.Create();
        document.Sections[0].Borders.TopStyle = WordBorderStyle.Single;
        document.Sections[0].Borders.TopSize = OfficeLength.Points(1);
        document.AddParagraph("First page");
        WordSection continued = document.AddSection(WordSectionBreakType.Continuous);
        continued.Borders.TopStyle = WordBorderStyle.Single;
        continued.Borders.TopSize = OfficeLength.Points(1);
        continued.AddParagraph("Same page");

        string html = document.ToHtml(new WordHtmlExportOptions { IncludeSectionMetadata = true, DocumentOutput = { DefaultStyles = OfficeHtmlStyleDelivery.None } });
        HtmlToWordResult conversion = HtmlConversionDocument.Parse(html).ConvertToWordWithEvidence(new HtmlWordExportOptions { SectionTagHandling = WordHtmlSectionTagHandling.WordSection });
        using WordDocument roundTrip = conversion.Value;

        Assert.Equal(WordBorderStyle.Single, roundTrip.Sections[1].Borders.TopStyle);
    }
}
