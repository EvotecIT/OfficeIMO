using System.Text.RegularExpressions;
using System.Text;
using OfficeIMO.Html;
using OfficeIMO.Html.Pdf;
using OfficeIMO.Pdf;
using OfficeIMO.TestAssets;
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
    public void HtmlContinuesInTheWidthOfTheNextColumn() {
        string lines = string.Concat(Enumerable.Range(1, 160).Select(_ => "<p><a href='https://example.com/line'>one two three four five six</a></p>"));
        var columns = new PdfMultiColumnOptions {
            ColumnDefinitions = new[] { new PdfFlowColumn(PdfColumnWidth.Relative(3)), new PdfFlowColumn(PdfColumnWidth.Relative(1)) }
        };
        // Page settings and limits of a PDF file have no meaning here and are ignored.
        var options = new HtmlPdfExportOptions { PdfOptions = new PdfCreateOptions { PageWidth = OfficeLength.Points(100), MaxGeneratedOutputBytes = 10 } };
        byte[] pdf = PdfDocument.Create(document => document.Content(content => content.Columns(column => column.Html(lines, options), columns))).ToBytes();

        IReadOnlyList<PdfLogicalLinkAnnotation> links = PdfDocumentReadResult.Load(pdf).GetLinksByUri("https://example.com/line");
        var page = new PdfCreateOptions();
        double left = page.MarginLeft.ToPoints(), right = (page.PageWidth - page.MarginRight).ToPoints();
        Assert.All(links, link => Assert.InRange(link.X2, left, right + 1D));
        Assert.Contains(links, link => link.PageNumber == 1 && link.X1 > left + (right - left) / 2D);
        Assert.Contains(links, link => link.PageNumber == 2 && Math.Abs(link.X1 - left) < 1D);
        double[] distances = links.GroupBy(link => (link.PageNumber, Second: link.X1 > left + (right - left) / 2D)).Select(column => {
            double[] tops = column.Select(link => link.Y1).OrderBy(top => top).ToArray();
            return Math.Round(tops.Zip(tops.Skip(1), (lower, upper) => upper - lower).Max(), 1);
        }).ToArray();
        Assert.Single(distances.Distinct());
    }

    [Fact]
    public void HtmlUsesAFontThatOnlyItsColumnWidthSelects() {
        string font = Convert.ToBase64String(ManagedTextShapingTestAssets.CreateFontWithDistinctGlyphs('A', 'B'));
        string html = "<style>@font-face{font-family:Narrow;src:url(data:font/ttf;base64," + font + ")}"
            + "@media (max-width:400px){p{font-family:Narrow}}</style><p>ABAB</p>";
        byte[] pdf = PdfDocument.Create(document => document.Content(content => content.Row(row => {
            row.Column(PdfColumnWidth.Relative(1), left => left.Html(html));
            row.Column(PdfColumnWidth.Relative(1), right => right.Html(html));
        }).Html(html))).ToBytes();

        string?[] fonts = Assert.Single(PdfReadDocument.Open(pdf).Pages).GetTextSpans()
            .Where(span => span.Text.Contains('A')).OrderByDescending(span => span.Y).Select(span => span.BaseFont).ToArray();
        Assert.Equal(3, fonts.Length);
        Assert.Contains("EmbeddedFont", fonts[0], StringComparison.Ordinal);
        Assert.Equal(fonts[0], fonts[1]);
        Assert.NotEqual(fonts[0], fonts[2]);

        // Columns and elements have settings of their own, and the page writes the fonts.
        byte[] columns = PdfDocument.Create(document => document.Content(content => content.Columns(column => column
            .Element(element => element.Rotate(180D).Content(inner => inner.Html(html))).Html(html), new PdfMultiColumnOptions { ColumnCount = 2 }))).ToBytes();
        PdfTextSpan[] spans = Assert.Single(PdfReadDocument.Open(columns).Pages).GetTextSpans().Where(span => span.Text.Contains('A')).ToArray();
        Assert.Equal(2, spans.Length);
        Assert.All(spans, span => Assert.Contains("EmbeddedFont", span.BaseFont, StringComparison.Ordinal));
    }

    [Fact]
    public void FramesInHtmlFollowTheSettingsOfTheDocument() {
        const string Html = "<iframe width='300' height='40' srcdoc='<p>Inside a frame</p>'></iframe>"
            + "<svg width='300' height='40'><foreignObject width='300' height='40'><p>Inside a drawing</p></foreignObject></svg>";
        byte[] pdf = PdfDocument.Create(document => document.Content(content => content.Html(Html)),
            new PdfCreateOptions { PageWidth = OfficeLength.Points(400), PageHeight = OfficeLength.Points(500) }).ToBytes();

        string text = PdfReadDocument.Open(pdf).ExtractText();
        Assert.Contains("Inside a frame", text, StringComparison.Ordinal);
        Assert.Contains("Inside a drawing", text, StringComparison.Ordinal);
    }

    [Fact]
    public void ALossInTheActualPlaceIsLeftToTheSaveWhenTheHtmlRefusesLoss() {
        const string Html = "<div style='width:500px;height:20px;background:red'></div>";
        var options = new HtmlPdfExportOptions { LossPolicy = OfficeLossPolicy.Fail };
        PdfDocument document = PdfDocument.Create(pdf => pdf.Content(content => content.Row(row => {
            // The same finding in HTML that permits loss doesn't hide the one that counts.
            row.Column(PdfColumnWidth.Relative(1), left => left.Html(Html));
            row.Column(PdfColumnWidth.Relative(1), right => right.Html(Html, options));
        })));

        Assert.ThrowsAny<OfficeConversionException>(() => document.ToBytes());
        Assert.NotEmpty(document.ToBytes(new PdfSaveOptions { LossPolicy = OfficeLossPolicy.Report }));
    }

    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public void FontsOfTheSameNameStayApart(bool declared) {
        (string Html, HtmlPdfExportOptions Options) Create(params int[] scalars) {
            byte[] font = ManagedTextShapingTestAssets.CreateFontWithDistinctGlyphs(scalars);
            var options = new HtmlPdfExportOptions();
            if (!declared) options.Fonts.Add("Brand", font);
            return ((declared ? "<style>@font-face{font-family:Brand;src:url(data:font/ttf;base64," + Convert.ToBase64String(font) + ")}</style>" : "")
                + "<p style='font-family:Brand'>A</p>", options);
        }
        // The same glyph number is a different letter in each font.
        var first = Create('A', 'B');
        var second = Create('0', 'A');
        byte[] pdf = PdfDocument.Create(document => document.Content(content => content
            .Html(first.Html, first.Options).Html(second.Html, second.Options).Html(first.Html, first.Options))).ToBytes();

        Assert.Equal(2, Regex.Matches(Encoding.ASCII.GetString(pdf), "/FontFile2 ").Count);
    }

    [Fact]
    public void HtmlReadsLocalFilesOnlyWhenItsOwnOptionsAllowIt() {
        string folder = Path.Combine(Path.GetTempPath(), "officeimo-html-content-" + Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(folder);
        try {
            string file = Path.Combine(folder, "index.html");
            File.WriteAllText(Path.Combine(folder, "style.css"), "p::before{content:'Secret '}");
            File.WriteAllText(file, "<link rel='stylesheet' href='style.css'><p>Text</p>");
            HtmlConversionDocument html = HtmlConversionDocument.Load(file);
            string Read(HtmlPdfExportOptions settings) => PdfReadDocument.Open(PdfDocument.Create(
                document => document.Content(content => content.Html(html, settings)),
                new PdfCreateOptions { ResourcePolicy = PdfResourcePolicy.CreateTrustedHost() }).ToBytes()).ExtractText();

            var options = new HtmlPdfExportOptions();
            Assert.DoesNotContain("Secret", Read(options), StringComparison.Ordinal);
            options.PdfOptions.ResourcePolicy = PdfResourcePolicy.CreateTrustedHost();
            Assert.Contains("Secret", Read(options), StringComparison.Ordinal);
        } finally {
            Directory.Delete(folder, recursive: true);
        }
    }

    [Fact]
    public void FieldsWithTheSameNameInTwoPiecesOfHtmlStaySeparate() {
        const string Html = "<input name='customer' value='A'>"
            + "<input type='radio' name='size' value='s'><input type='radio' name='size' value='l' checked>";
        byte[] pdf = PdfDocument.Create(document => document.Content(content => content.Html(Html).Html(Html))).ToBytes();

        Assert.Equal(new[] { "customer", "customer-2", "size", "size-2" },
            PdfInspector.Inspect(pdf).FormFields.Select(field => field.Name!).OrderBy(name => name, StringComparer.Ordinal));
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
