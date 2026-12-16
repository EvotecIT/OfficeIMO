using AngleSharp.Html.Parser;
using OfficeIMO.Html;
using OfficeIMO.Word;
using OfficeIMO.Word.Html;
using Xunit;

namespace OfficeIMO.Tests;

public partial class HtmlWordToHtml {
    // Word's cell width takes in the cell's margins. As a content box the padding widened the narrow columns
    // of a form, so a label column took space from the value column beside it.
    [Fact]
    public void WordToHtml_TableCellWidth_TakesInTheCellMargins() {
        using WordDocument document = WordDocument.Create();
        WordTable table = document.AddTable(1, 2);
        table.Rows[0].Cells[0].Width = WordTableWidth.Length(OfficeLength.Points(72));
        table.Rows[0].Cells[0].Paragraphs[0].Text = "Label";
        table.Rows[0].Cells[1].Width = WordTableWidth.Length(OfficeLength.Points(216));
        table.Rows[0].Cells[1].Paragraphs[0].Text = "Value";

        string output = document.ToHtml(new WordHtmlExportOptions());

        var html = new HtmlParser().ParseDocument(output);
        Assert.All(html.QuerySelectorAll("td"), _ => Assert.Contains("box-sizing:border-box", _.GetAttribute("style") ?? string.Empty, StringComparison.Ordinal));

        HtmlToWordResult conversion = HtmlConversionDocument.Parse(output).ConvertToWordWithEvidence(new HtmlWordExportOptions());
        using WordDocument roundTrip = conversion.Value;
        Assert.DoesNotContain(conversion.Report.NativeDiagnostics, _ => _.Source?.EndsWith(":box-sizing", StringComparison.OrdinalIgnoreCase) == true);
        Assert.Equal(WordTableWidth.Length(OfficeLength.Points(72)), roundTrip.Tables[0].Rows[0].Cells[0].Width);
    }

    [Theory]
    [InlineData("border-box", false)]
    [InlineData("border-box !important", false)]
    [InlineData("content-box", true)]
    public void HtmlToWord_TableCellBoxSizing_AcceptsABorderBox(string value, bool reported) {
        string html = $"<table><tr><td style=\"width:72pt;box-sizing:{value}\">Cell</td></tr></table>";

        HtmlToWordResult conversion = HtmlConversionDocument.Parse(html).ConvertToWordWithEvidence(new HtmlWordExportOptions());
        using WordDocument document = conversion.Value;

        bool found = conversion.Report.NativeDiagnostics.Any(_ => _.Source?.EndsWith(":box-sizing", StringComparison.OrdinalIgnoreCase) == true);
        Assert.Equal(reported, found);
    }
}
