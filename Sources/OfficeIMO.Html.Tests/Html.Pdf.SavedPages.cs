using OfficeIMO.Html.Pdf;
using OfficeIMO.Pdf;
using Xunit;

namespace OfficeIMO.Html.Tests;

public sealed class HtmlPdfSavedPagesTests {
    private const string Picture = "data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8BQDwAEhQGAhKmMIQAAAABJRU5ErkJggg==";

    // Saving draws each page as it is written and then lets go of it; a PdfDocument keeps every page.
    [Theory]
    [InlineData("plain text")]
    [InlineData("plain text", true)]
    [InlineData("plain text", false, true)]
    [InlineData("<a href='#end'>link</a> and <b style='opacity:.5'>faded</b> text")]
    [InlineData("<img alt='dot' width='20' height='20' src='" + Picture + "'>")]
    [InlineData("<input name='field' value='text'>")]
    [InlineData("日本語 \U0001F600 \uE123")]
    public async Task SavingWritesTheSameFileAsTheDocumentModel(string content, bool numbersPages = false, bool checksAccessibility = false) {
        string html = "<style>td{border:1px solid #999}h1{break-before:page}</style><h1>First</h1><table><thead><tr><th>Head</th></tr></thead>"
            + string.Concat(Enumerable.Range(0, 80).Select(row => $"<tr><td>Row {row}</td></tr>")) + "</table>"
            + $"<h1>Second</h1><p>{content}</p><h1 id='end'>Last</h1>";
        var document = HtmlConversionDocument.Parse(html);
        using var footer = PdfDocument.Create();
        if (numbersPages) footer.Footer(running => running.Content(context => body => body.Paragraph(paragraph =>
            paragraph.AddText($"Page {context.PageNumber} of {context.TotalPages}")), OfficeLength.Points(5)));
        var options = new HtmlPdfExportOptions { PdfOptions = footer.Options.Clone(), CheckAccessibility = checksAccessibility };
        byte[] expected = document.ToPdf(options).ToBytes();

        using var saved = new MemoryStream();
        document.SaveAsPdf(saved, options);
        using var savedAsync = new MemoryStream();
        await document.SaveAsPdfAsync(savedAsync, options);

        Assert.Equal(expected, saved.ToArray());
        Assert.Equal(expected, savedAsync.ToArray());
    }

    // Saving keeps the rows and grid lines of a long table in a compact form until their page is written.
    [Theory]
    [InlineData("border-collapse:separate;border-spacing:1px 2px")]
    [InlineData("border-collapse:collapse")]
    [InlineData("border-collapse:collapse", "position:relative;top:3px;opacity:.9")]
    public void SavingALongTableWritesTheSameFileAsTheDocumentModel(string table, string wrapper = "") {
        static string Cells(int row) => (row % 97) switch {
            5 => "<td rowspan='2'>Two rows</td><td>a</td><td>b</td>",
            6 => "<td>c</td><td>d</td>",
            20 => "<td colspan='3' style='border:3px double red'>Wide</td>",
            40 => $"<td>{string.Concat(Enumerable.Repeat("Many words. ", 60))}</td><td style='position:relative;left:2px'>moved</td><td></td>",
            _ => $"<td id='c{row}'>Row {row}</td><td><a href='#c{(row * 7) % 1200}'>link</a> <b>{row * 31 % 1000}</b></td><td>{(row % 3 == 0 ? "ąę €" : "x")}</td>"
        };
        string html = $"<style>table{{{table};width:100%}}td,th{{border:1px solid #888;padding:2px}}tr:nth-child(even){{background:#eef}}</style><div style='{wrapper}'><table>"
            + "<thead><tr><th>A</th><th>B</th><th>C</th></tr></thead><tfoot><tr><td colspan='3'>End</td></tr></tfoot><tbody>"
            + string.Concat(Enumerable.Range(0, 1200).Select(row => $"<tr>{Cells(row)}</tr>")) + "</tbody></table></div>";
        var document = HtmlConversionDocument.Parse(html);
        byte[] expected = document.ToPdf().ToBytes();

        using var saved = new MemoryStream();
        document.SaveAsPdf(saved);

        Assert.True(expected.AsSpan().SequenceEqual(saved.ToArray()), "The saved file differs from the document model.");
    }

    // The first rendering of a long source uses its parsed tree itself and lets go of it. Later readers parse the source
    // again, and later renderings use a copy of that tree.
    [Fact]
    public void LongSourceCanBeRenderedAndReadAgain() {
        var document = HtmlConversionDocument.Parse("<!doctype html><title>Long</title><!--" + new string('x', 1_000_000) + "--><h1>One <i>two</i> three</h1><p id='kept'>Text</p>"
            + "<math><mfrac><mn>1</mn><mi>x</mi></mfrac></math><select><option>a<option selected>b</select><textarea>\nlines</textarea>"
            + "<svg width='20' height='20'><circle cx='9' cy='9' r='5'/></svg><template><p>hidden</p></template><details open><summary>More</summary>shown</details>");
        byte[] first = document.ToPdf().ToBytes();

        Assert.Equal(first, document.ToPdf().ToBytes());
        Assert.Equal("Text", document.Document.QuerySelector("#kept")?.TextContent);
        Assert.Equal(first, document.ToPdf().ToBytes());
    }
}
