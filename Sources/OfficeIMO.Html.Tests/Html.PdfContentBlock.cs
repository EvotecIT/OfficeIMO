using OfficeIMO.Html;
using OfficeIMO.Html.Pdf;
using OfficeIMO.Pdf;
using Xunit;

namespace OfficeIMO.Tests;

public sealed class HtmlPdfContentBlockTests {
    [Fact]
    public void HtmlBetweenOtherContentKeepsTextLinksHeadingsAndTags() {
        var options = new PdfCreateOptions { CreateOutlineFromHeadings = true }.EnableTaggedPdfCatalogMarkers();
        const string Html = "<style>@page{size:A6;margin:5cm}body{margin:200px}</style><h2 id='details'>Details</h2>"
            + "<p>Any <strong>HTML</strong> with <a href='https://example.com/terms'>terms</a> and <a href='#details'>an anchor</a>.</p>";
        byte[] pdf = PdfDocument.Create(document => document.Content(content => content
            .H1("Report")
            .Html(Html)
            .H1("Appendix")
            // The same ids again: each anchor belongs to its own HTML.
            .Html(Html)
            .Paragraph(paragraph => paragraph.AddText("Text after it"))), options).ToBytes();

        PdfReadDocument read = PdfReadDocument.Open(pdf);
        AssertInOrder(read.ExtractText(), "Report", "Details", "HTML", "Appendix", "Details", "Text after it");
        Assert.Single(read.Pages);
        PdfDocumentReadResult result = PdfDocumentReadResult.Load(pdf);
        Assert.Equal(2, result.GetLinksByUri("https://example.com/terms").Count);
        string[] targets = result.Links.Where(link => link.DestinationName != null).Select(link => link.DestinationName!).ToArray();
        Assert.Equal(2, targets.Distinct().Count());
        Assert.All(targets, target => Assert.Contains(read.NamedDestinations, destination => destination.Name == target));
        Assert.Equal(new[] { "Report", "Details", "Appendix", "Details" }, Flatten(read.Bookmarks).Select(bookmark => bookmark.Title));
        string[] roles = PdfInspector.Inspect(pdf).TaggedContent!.StructureElements.Select(element => element.StructureType!).ToArray();
        Assert.Equal(2, roles.Count(role => role == "H1"));
        Assert.Equal(2, roles.Count(role => role == "H2"));
        Assert.Contains("Link", roles);
    }

    [Fact]
    public void HtmlInAColumnStaysInItsWidth() {
        string words = string.Join(" ", Enumerable.Repeat("word", 80));
        byte[] pdf = PdfDocument.Create(document => document.Content(content => content.Row(row => {
            row.Column(PdfColumnWidth.Relative(1), left => left.Paragraph(paragraph => paragraph.AddText("Left")));
            row.Column(PdfColumnWidth.Relative(1), right => right
                .Html("<div><a href='https://example.com/wide'>" + words + "</a></div>")
                .Paragraph(paragraph => paragraph.AddHyperlink("Below", "https://example.com/below")));
        }))).ToBytes();

        PdfDocumentReadResult read = PdfDocumentReadResult.Load(pdf);
        IReadOnlyList<PdfLogicalLinkAnnotation> lines = read.GetLinksByUri("https://example.com/wide");
        double pageWidth = new PdfCreateOptions().PageWidth.ToPoints();
        Assert.True(lines.Count > 3);
        Assert.All(lines, line => Assert.InRange(line.X1, pageWidth / 2D, pageWidth));
        Assert.All(lines, line => Assert.InRange(line.X2, pageWidth / 2D, pageWidth));
        PdfLogicalLinkAnnotation below = Assert.Single(read.GetLinksByUri("https://example.com/below"));
        double end = lines.Min(line => line.Y1);
        Assert.InRange(below.Y2, end - 20D, end + 1D);
    }

    [Fact]
    public void HtmlTableContinuesOnTheNextPagesWithItsHeader() {
        string rows = string.Concat(Enumerable.Range(1, 90).Select(row => $"<tr><td>Row-{row:000}</td><td>Value</td></tr>"));
        byte[] pdf = PdfDocument.Create(document => document.Content(content => {
            for (int line = 0; line < 12; line++) content.Paragraph(paragraph => paragraph.AddText("Before"));
            content.Html("<table><thead><tr><th>Name</th><th>Amount</th></tr></thead><tbody>" + rows + "</tbody></table>")
                .Paragraph(paragraph => paragraph.AddText("After the table"));
        })).ToBytes();

        string[] pages = PdfReadDocument.Open(pdf).Pages.Select(page => page.ExtractText()).ToArray();
        Assert.True(pages.Length > 1);
        Assert.Contains("Before", pages[0], StringComparison.Ordinal);
        Assert.Contains("Row-001", pages[0], StringComparison.Ordinal);
        Assert.All(pages, page => Assert.Contains("Amount", page, StringComparison.Ordinal));
        string all = string.Concat(pages);
        for (int row = 1; row <= 90; row++) Assert.Equal(2, all.Split(new[] { $"Row-{row:000}" }, StringSplitOptions.None).Length);
        AssertInOrder(pages[pages.Length - 1], "Row-090", "After the table");
    }

    [Fact]
    public void FindingsReachTheOptionsAndTheSaveReport() {
        const string Html = "<p>Kept</p><div style='position:fixed;top:0'>Page header</div>";
        OfficeConversionReport? reported = null;
        var options = new HtmlPdfExportOptions { OnReport = report => reported = report };
        PdfDocument pdf = PdfDocument.Create(document => document.Content(content => content.Html(Html, options)));

        Assert.Contains(reported!.Diagnostics, finding => finding.Code == HtmlRenderDiagnosticCodes.PositioningModeUnsupported);
        using var output = new MemoryStream();
        Assert.Contains(pdf.Save(output).Diagnostics, finding => finding.Code == HtmlRenderDiagnosticCodes.PositioningModeUnsupported);

        Assert.Throws<HtmlConversionException>(() => PdfDocument.Create(document => document.Content(content =>
            content.Html(Html, new HtmlPdfExportOptions { LossPolicy = OfficeLossPolicy.Fail }))));
    }

    private static IEnumerable<PdfBookmarkItem> Flatten(IEnumerable<PdfBookmarkItem> bookmarks) =>
        bookmarks.SelectMany(bookmark => new[] { bookmark }.Concat(Flatten(bookmark.Children)));

    private static void AssertInOrder(string text, params string[] parts) {
        int from = 0;
        foreach (string part in parts) {
            int found = text.IndexOf(part, from, StringComparison.Ordinal);
            Assert.True(found >= 0, $"'{part}' is missing after position {from} in: {text}");
            from = found + part.Length;
        }
    }
}
