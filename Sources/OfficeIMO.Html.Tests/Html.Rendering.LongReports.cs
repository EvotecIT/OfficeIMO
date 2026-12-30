using System.Text;
using OfficeIMO.Html;
using OfficeIMO.Html.Pdf;
using OfficeIMO.Pdf;
using Xunit;

namespace OfficeIMO.Tests;

public sealed partial class HtmlRenderingTests {
    [Fact]
    public void HtmlRender_LongReportTableNeedsNoRaisedLimit() {
        const int rows = 6_000;
        var html = new StringBuilder("<style>table{border-collapse:collapse}td{border:1px solid;font:8px Arial}</style><iframe srcdoc='A small frame'></iframe><table>");
        for (int row = 0; row < rows; row++) {
            html.Append("<tr>");
            for (int column = 0; column < 9; column++) html.Append("<td>R").Append(row).Append('C').Append(column).Append("</td>");
            html.Append("</tr>");
        }
        string source = html.Append("</table>").ToString();

        PdfReadDocument pdf = PdfReadDocument.Open(HtmlConversionDocument.Parse(source).ToPdf().ToBytes());

        Assert.Contains("R0C0", pdf.Pages[0].ExtractText(), StringComparison.Ordinal);
        Assert.Contains("R5999C8", pdf.Pages[pdf.Pages.Count - 1].ExtractText(), StringComparison.Ordinal);
        Assert.Equal(nameof(HtmlConversionLimits.MaxHtmlNodes), Assert.Throws<OfficeLimitExceededException>(() =>
            HtmlConversionDocument.Parse(source, HtmlLoadOptions.UntrustedDefaults)).LimitName);
    }

    [Fact]
    public void HtmlRender_LargeTableInANestedFrameNeedsNoRaisedLimit() {
        string rows = string.Concat(Enumerable.Range(0, 900).Select(row => "<tr>" + string.Concat(Enumerable.Repeat("<td>x</td>", 70)) + "</tr>"));

        HtmlRenderDocument rendered = HtmlRenderTestDriver.Render(
            "<iframe width='420' height='220' srcdoc='" + System.Net.WebUtility.HtmlEncode("<iframe width='400' height='200' srcdoc='<style>table{border-collapse:collapse}td{border:1px solid;padding:0;font:2px/2px Arial}</style><p>Framed report</p><table>" + rows + "</table>'></iframe>") + "'></iframe>",
            new HtmlRenderOptions());

        Assert.Contains("Framed report", rendered.Text, StringComparison.Ordinal);
    }

    [Fact]
    public void HtmlRender_PaginatesPastOneThousandPagesByDefault() {
        var options = new HtmlRenderOptions { Mode = HtmlRenderMode.Paged };
        string html = string.Concat(Enumerable.Range(1, 1_001).Select(page => "<p style='break-after:page'>Page " + page + "</p>"));

        HtmlRenderDocument rendered = HtmlRenderTestDriver.Render(html, options);

        Assert.Contains("Page 1001", rendered.Text, StringComparison.Ordinal);
    }

    [Fact]
    public void HtmlRenderOptions_WorkLimitsGrowWithTheDocumentUnlessSet() {
        var options = new HtmlRenderOptions { MaxProjectedVisuals = 7, DocumentNodeCount = 500_000 };
        HtmlRenderOptions clone = options.Clone();

        Assert.True(clone.MaxLayoutOperations > new HtmlRenderOptions().MaxLayoutOperations);
        Assert.True(clone.MaxCollapsedTableBorderSegments > new HtmlRenderOptions().MaxCollapsedTableBorderSegments);
        Assert.Equal(7, clone.MaxProjectedVisuals);
    }
}
