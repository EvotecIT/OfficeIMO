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

    // Rendering a long source lets go of its parsed tree, so later readers parse it again.
    [Fact]
    public void LongSourceCanBeRenderedAndReadAgain() {
        var document = HtmlConversionDocument.Parse("<!doctype html><title>Long</title><!--" + new string('x', 1_000_000) + "--><p id='kept'>Text</p>");
        byte[] first = document.ToPdf().ToBytes();

        Assert.Equal(first, document.ToPdf().ToBytes());
        Assert.Equal("Text", document.Document.QuerySelector("#kept")?.TextContent);
        Assert.Equal(first, document.ToPdf().ToBytes());
    }
}
