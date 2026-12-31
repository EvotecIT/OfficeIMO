using OfficeIMO.Drawing;
using OfficeIMO.Html;
using OfficeIMO.Html.Pdf;
using Xunit;
using PdfCore = OfficeIMO.Pdf;

namespace OfficeIMO.Tests;

public sealed partial class HtmlRenderingTests {
    /// <summary>Tables in the blocks of a flex or grid row repeat their headers on every page they reach, and no row is lost or doubled.</summary>
    [Theory]
    [InlineData("display:flex;flex-wrap:wrap", "", "")]
    [InlineData("display:flex;flex-wrap:wrap-reverse", "", "")]
    [InlineData("display:flex;flex-direction:row-reverse;flex-wrap:wrap", "", "")]
    [InlineData("display:grid;grid-template-columns:150px 150px", "grid-row:1/3", "")]
    [InlineData("display:grid;grid-template-columns:150px 150px", "grid-column:1/3", "")]
    [InlineData("display:flex;flex-wrap:wrap", "", "display:flex")]
    [InlineData("display:grid;grid-template-columns:150px 150px", "", "display:grid")]
    [InlineData("display:flex;flex-wrap:wrap;align-items:flex-start", "aspect-ratio:1/2", "")]
    [InlineData("display:flex;flex-wrap:wrap;align-items:flex-start", "min-height:330px", "")]
    public void HtmlParallelRows_RepeatTableHeadersInEachBlock(string container, string firstItem, string inner) {
        string html = "<style>@page{size:300px 200px;margin:0}body{margin:0;font:10px/20px Arial}td,th{padding:0;height:20px}table{border-spacing:0}"
            + ".r>*{width:150px}</style><p style='margin:0'>Intro</p><div class='r' style='" + container + "'>"
            + "<div style='" + firstItem + "'>" + ParallelRegionTable("A", 14) + "</div>"
            + "<div><div style='" + inner + "'><div>" + ParallelRegionTable("B", 23) + "</div></div></div>"
            + "<div>" + ParallelRegionTable("C", 12) + "</div></div><p style='margin:0'>End</p>";
        HtmlRenderDocument rendered = HtmlRenderTestDriver.Render(html, new HtmlRenderOptions { Mode = HtmlRenderMode.Paged });

        AssertParallelRegionTable(rendered, "A", 14);
        AssertParallelRegionTable(rendered, "B", 23);
        AssertParallelRegionTable(rendered, "C", 12);
        Assert.Single(ParallelRegionText(rendered), item => item.Text.Text == "End");
        Assert.DoesNotContain(rendered.NativeDiagnostics, diagnostic => diagnostic.Code == HtmlRenderDiagnosticCodes.TableHeaderRepeatSuppressed);
    }

    /// <summary>A block that may grow holds its repeated headers, so the next row starts below its last table row.</summary>
    [Theory]
    [InlineData("min-height:1px")]
    [InlineData("max-height:900px")]
    public void HtmlParallelRows_NextRowStartsBelowRepeatedHeaders(string limit) {
        var text = RenderDividedRows("<div style='" + limit + "'>" + ParallelRegionTable("A", 18) + "</div><div>Beside</div><div>Next</div>");

        // The pages hold 8, 9 and 1 of the 18 rows below the repeated header.
        (int page, double y, _) = Assert.Single(text, item => item.Text.Text == "A17");
        (int nextPage, double nextY, _) = Assert.Single(text, item => item.Text.Text == "Next");
        Assert.Equal(page, nextPage);
        Assert.InRange(nextY, y + 19.9D, 200D);
    }

    /// <summary>A row stays on its page when only columns or a forced break lie between it and the next row.</summary>
    [Theory]
    [InlineData("break-after:avoid-column", "break-inside:avoid;height:60px")]
    [InlineData("break-after:avoid", "break-before:page")]
    public void HtmlParallelRows_KeepsOnlyApplyBetweenRowsOfAPage(string first, string second) {
        string lines = string.Concat(Enumerable.Range(0, 12).Select(index => "<p>L" + index + "</p>"));
        var text = RenderDividedRows("<div>" + lines + "</div><div>Beside</div><div style='height:130px;" + first + "'>Row</div><div>Beside</div>"
            + "<div style='" + second + "'>Next</div>");

        Assert.Equal(1, Assert.Single(text, item => item.Text.Text == "L11").Page);
        Assert.Equal(1, Assert.Single(text, item => item.Text.Text == "Row").Page);
        Assert.Equal(2, Assert.Single(text, item => item.Text.Text == "Next").Page);
    }

    private static IReadOnlyList<(int Page, double Y, HtmlRenderText Text)> RenderDividedRows(string rows) =>
        ParallelRegionText(HtmlRenderTestDriver.Render("<!DOCTYPE html><style>@page{size:300px 200px;margin:0}body{margin:0;font:10px/20px Arial}td,th{padding:0;height:20px}"
            + "table{border-spacing:0}p{margin:0}.r{display:flex;flex-wrap:wrap;align-items:flex-start}.r>*{width:150px}</style><p>Intro</p><div class='r'>"
            + rows + "</div>", new HtmlRenderOptions { Mode = HtmlRenderMode.Paged }));

    /// <summary>A transform moves each page's part of a table with its repeated header, on to the pages where that puts it.</summary>
    [Theory]
    [InlineData("transform:translateY(60px)")]
    [InlineData("transform:translateY(-60px)")]
    [InlineData("transform:translateY(500px)")]
    [InlineData("translate:0 60px")]
    public void HtmlTables_MovedBeyondThePageMarginRepeatTheirHeader(string move) {
        string html = "<style>@page{size:300px 220px;margin:10px}body{margin:0;font:10px/20px Arial}td,th{padding:0;height:20px}table{border-spacing:0}</style>"
            + "<p style='margin:0;height:60px'>Intro</p><div style='" + move + "'>" + ParallelRegionTable("A", 25) + "</div>";
        PdfCore.PdfDocument pdf = PdfCore.PdfDocument.Load(new MemoryStream(HtmlConversionDocument.Parse(html).ToPdf().ToBytes()));
        var text = pdf.Pages.SelectMany(page => page.GetTextSpans().Select(span => (Text: span.Text.Trim(), span.Y,
            Height: page.GetPageSizeInPoints().Height))).ToArray();

        // The introduction leaves 7 of 10 lines for the table on the first page, and each of its pages starts with the header.
        Assert.Equal(4, text.Count(item => item.Text == "AH"));
        for (int index = 0; index < 25; index++) Assert.Single(text, item => item.Text == "A" + index);
        Assert.All(text, item => Assert.InRange(item.Y, 0D, item.Height));
    }

    /// <summary>Hundreds of rows that cross pages stay within the default layout limit and repeat every header.</summary>
    [Fact]
    public void HtmlParallelRows_HundredsOfRowsRepeatTheirHeaders() {
        const int count = 200;
        string html = "<style>@page{size:300px 200px;margin:0}body{margin:0;font:10px/20px Arial}td,th{padding:0;height:20px}table{border-spacing:0}"
            + ".r{display:flex}.r>*{width:150px}</style><main>"
            + string.Concat(Enumerable.Range(0, count).Select(index => "<div class='r'><div>" + ParallelRegionTable("A" + index + "-", 6)
                + "</div><div>" + ParallelRegionTable("B" + index + "-", 4) + "</div></div>")) + "</main>";
        HtmlRenderDocument rendered = HtmlRenderTestDriver.Render(html, new HtmlRenderOptions { Mode = HtmlRenderMode.Paged });

        Assert.DoesNotContain(rendered.NativeDiagnostics, diagnostic => diagnostic.Code == HtmlRenderDiagnosticCodes.TableHeaderRepeatSuppressed);
        var text = ParallelRegionText(rendered);
        Assert.Equal(count * 10, text.Where(item => !item.Text.Text.EndsWith("H", StringComparison.Ordinal)).Select(item => item.Text.Text).Distinct().Count());
        Assert.All(text.GroupBy(item => (item.Page, item.Text.Text.Split('-')[0])), part =>
            Assert.EndsWith("H", part.OrderBy(item => item.Y).First().Text.Text, StringComparison.Ordinal));
    }

    private static string ParallelRegionTable(string name, int rows) => "<table><thead><tr><th>" + name + "H</th></tr></thead><tbody>"
        + string.Concat(Enumerable.Range(0, rows).Select(index => "<tr><td>" + name + index + "</td></tr>")) + "</tbody></table>";

    private static IReadOnlyList<(int Page, double Y, HtmlRenderText Text)> ParallelRegionText(HtmlRenderDocument rendered) =>
        rendered.Pages.SelectMany((page, index) => page.Visuals.OfType<HtmlRenderText>().Select(text => (index, text.Y, text))).ToArray();

    private static void AssertParallelRegionTable(HtmlRenderDocument rendered, string name, int rows) {
        var text = ParallelRegionText(rendered);
        for (int index = 0; index < rows; index++) Assert.Single(text, item => item.Text.Text == name + index);
        var pages = text.Where(item => item.Text.Text.StartsWith(name, StringComparison.Ordinal)).GroupBy(item => item.Page).ToArray();
        Assert.True(pages.Length > 1);
        Assert.All(pages, page => Assert.Equal(name + "H", page.OrderBy(item => item.Y).First().Text.Text));
    }
}
