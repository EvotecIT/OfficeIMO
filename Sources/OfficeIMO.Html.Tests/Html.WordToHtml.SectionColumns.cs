using AngleSharp.Html.Parser;
using DocumentFormat.OpenXml.Wordprocessing;
using OfficeIMO.Word;
using OfficeIMO.Word.Html;
using Xunit;

namespace OfficeIMO.Tests;

// Word sections set in columns were written as one column.
public class HtmlWordToHtmlSectionColumns {
    [Fact]
    public void SectionColumnsBecomeCssColumnsWithTheirGapAndRule() {
        using var document = WordDocument.Create();
        WordSection section = document.Sections[0];
        section.ColumnCount = 3;
        section.ColumnsSpace = OfficeLength.Points(18);
        section.HasColumnSeparator = true;
        document.AddParagraph("Column text");

        var columns = Assert.Single(new HtmlParser().ParseDocument(document.ToHtml()).QuerySelectorAll("div.word-columns"));

        Assert.Equal("column-count:3;column-gap:24px;column-rule:1px solid #000", columns.GetAttribute("style"));
        Assert.Equal("Column text", columns.TextContent);
    }

    [Fact]
    public void EqualColumnsWithoutAGapUseWordsHalfInch() {
        using var document = WordDocument.Create();
        document.Sections[0].ColumnCount = 2;
        document.AddParagraph("Column text");

        var columns = Assert.Single(new HtmlParser().ParseDocument(document.ToHtml()).QuerySelectorAll("div.word-columns"));

        Assert.Equal("column-count:2;column-gap:48px", columns.GetAttribute("style"));
    }

    [Fact]
    public void OneColumnSectionHasNoColumnBox() {
        using var document = WordDocument.Create();
        document.AddParagraph("Body text");

        Assert.Empty(new HtmlParser().ParseDocument(document.ToHtml()).QuerySelectorAll("div.word-columns"));
    }

    [Fact]
    public void HeaderAndFooterKeepTheFullWidthOutsideTheColumns() {
        using var document = WordDocument.Create();
        document.Sections[0].ColumnCount = 2;
        document.Sections[0].PageSetup.Header.AddParagraph("Running head");
        document.Sections[0].PageSetup.Footer.AddParagraph("Running foot");
        document.AddParagraph("Body text");

        var html = new HtmlParser().ParseDocument(document.ToHtml(new WordHtmlExportOptions { IncludeHeadersAndFooters = true, IncludeSectionMetadata = true }));

        var section = Assert.Single(html.QuerySelectorAll("section.word-section"));
        var columns = Assert.Single(section.QuerySelectorAll("div.word-columns"));
        Assert.Equal("Body text", columns.TextContent);
        Assert.Contains("Running head", section.TextContent, StringComparison.Ordinal);
        Assert.Contains("Running foot", section.TextContent, StringComparison.Ordinal);
    }

    [Fact]
    public void UnequalColumnsAreWrittenEvenlyAndReported() {
        using var document = WordDocument.Create();
        document.Sections[0].ColumnDefinitions = new[] {
            new WordSectionColumn(OfficeLength.Points(180), OfficeLength.Points(15)),
            new WordSectionColumn(OfficeLength.Points(300))
        };
        document.AddParagraph("Column text");

        var result = document.ConvertToHtmlWithEvidence(new WordHtmlExportOptions());

        var columns = Assert.Single(new HtmlParser().ParseDocument(result.RequireValue()).QuerySelectorAll("div.word-columns"));
        Assert.Equal("column-count:2;column-gap:20px", columns.GetAttribute("style"));
        Assert.Contains(result.Report.Diagnostics, _ => _.Code == "word-section-columns-approximated");
    }

    [Fact]
    public void ColumnBreakIsABlockTheBrowserBreaksAfter() {
        using var document = WordDocument.Create();
        document.Sections[0].ColumnCount = 2;
        WordParagraph paragraph = document.AddParagraph("Left");
        paragraph.AddBreak(WordBreakType.Column);
        paragraph.AddText("Right");

        var paragraphElement = Assert.Single(new HtmlParser().ParseDocument(document.ToHtml()).QuerySelectorAll("p"));

        var columnBreak = Assert.Single(paragraphElement.QuerySelectorAll("span.word-column-break"));
        Assert.Equal("display:block;break-after:column", columnBreak.GetAttribute("style"));
        Assert.Empty(paragraphElement.QuerySelectorAll("br"));
    }

    [Fact]
    public void ColumnBreakInsideARunStaysBetweenItsText() {
        using var document = WordDocument.Create();
        document.Sections[0].ColumnCount = 2;
        WordParagraph paragraph = document.AddParagraph("Left");
        paragraph.Edit(element => {
            Run run = element.Elements<Run>().Single();
            run.AppendChild(new Break { Type = BreakValues.Column });
            run.AppendChild(new Text("Right"));
        });

        var paragraphElement = Assert.Single(new HtmlParser().ParseDocument(document.ToHtml()).QuerySelectorAll("p"));

        var columnBreak = Assert.Single(paragraphElement.QuerySelectorAll("span.word-column-break"));
        Assert.Equal("Left", columnBreak.PreviousSibling?.TextContent);
        Assert.Equal("Right", columnBreak.NextSibling?.TextContent);
    }

    [Fact]
    public void TableWidthIsAShareOfOneColumn() {
        using var document = WordDocument.Create();
        // A 468pt text column in two columns half an inch apart: each column is 216pt wide.
        document.Sections[0].ColumnCount = 2;
        document.Sections[0].PageSetup.Header.AddTable(1, 1).Width = WordTableWidth.Length(OfficeLength.Points(108));
        document.AddTable(1, 1).Width = WordTableWidth.Length(OfficeLength.Points(108));

        var html = new HtmlParser().ParseDocument(document.ToHtml(new WordHtmlExportOptions { IncludeHeadersAndFooters = true }));

        Assert.StartsWith("width:50%", Assert.Single(html.QuerySelectorAll("div.word-columns > table")).GetAttribute("style"), StringComparison.Ordinal);
        Assert.StartsWith("width:23.08%", Assert.Single(html.QuerySelectorAll("header table")).GetAttribute("style"), StringComparison.Ordinal);
    }
}
